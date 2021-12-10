<%@ Language=VBScript %>
<% option explicit%>
<%
'************************************************************************
'*  ファイル名  : crw.asp
'*  機能概要    : 帳票プレビュー表示
'*  備考        :
'*  更新履歴    : 2007/08/16 Rev 7.8.16 新規作成  by 大庭
'*              : 2009/04/01 Rev 9.4.1 まれにエラーとなるバグ修正※SQLにORDER BY区追加 by M.Iiduka
'*              : 2010/02/10 Rev 10.2.10 SVF対応  by 樋野
'*              : Rev 21.12.10 No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114）・No6 by 吉村
'************************************************************************

Response.Buffer = TRUE 

Dim rptServer
Dim fName
Dim bRunSuccess
Dim bHeaderAdded
Dim iWhichRpt
%>

<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/dispStatus.asp"-->	
<!--#INCLUDE FILE="../../common/putlog.asp"-->
<!--#INCLUDE FILE="../../common/fccommon.asp"-->

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = SELL_StyleSheet %>">

<script language="javascript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();

//プレビュー実行後のコマンド画面の変更処理(検索データ有り) → プレビューボタン使用可能
function CommandRedrawOK()
{
	parent.fraCommand.imgKensaku.removeAttribute("disabled");
	parent.fraCommand.imgKensaku.src="../images/preview.gif";
}

-->
</script>
<%

Dim agstrSessionID		'ｾｯｼｮﾝID
Dim agstrUserID			'ﾕｰｻﾞｰID
Dim agintTenpoKbn		'店舗区分（0:店舗 1:本部 2:配送部門）
Dim agstrDateTime		'作成日時
Dim agstrKigyoCd		'企業CD
Dim agstrTenpoCd		'店舗CD
Dim apstrTenpoCd		'店舗CD
Dim apstrSelKigyoCd				'選択企業CD
Dim aplngKigyoCd				'所属企業CD
Dim apstrAllTenpoCd				'全店舗CD
Dim apblnFlgOutputSumTenpo		'店舗総合計出力フラグ
Dim apblnFlgTenpoNoSelect		'店舗選択無しフラグ
Dim apblnFlgTenpoMultiSelect	'店舗複数選択フラグ
Dim apstrKigyoCdLoop			'ﾙｰﾌﾟ処理内企業CD
Dim apstrTenpoCdCSVLoop			'ﾙｰﾌﾟ処理内店舗CDCSV
Dim xKigyoCd

Dim agstrPrcID			'GAR640;通常 GAR641;FCｼﾞｰ GAR642;FCｻﾞｰ GAR643;SVR
Dim agselKigyoCd		'企業セレクトボックス値
Dim agselTenpoCd		'店舗セレクトボックス値
Dim agAllTenpoCd		'対象店舗（カンマ編集値）
Dim apstrReqSelKigyo	'選択企業CD(未選択時"0")
Dim apstrReqSelTenpoCSV	'選択店舗CD(未選択時"NOSELECT"、gar021以降の場合"企業CD + 店舗CD")
Dim agstrUriZeiKbn		'総売上/純売上 税抜/税込
Dim agstrFromDate		'開始日（yyyy/mm/dd）
Dim agstrToDate			'終了日（yyyy/mm/dd）
Dim agstrFromToDate		'対象範囲(ワーク出力用 yyyy年mm月dd日～yyyy年mm月dd日)
Dim agstrNewPage		'改頁Keyラジオ値
Dim agstrKigyoKbn		'企業区分
Dim xNewPageKey			'改頁Key

'Const RPT_NAME = "gar640r200.ReportServer"

'ループ処理用変数
Dim aparrKigyoLoopDataTbl		'企業CDﾙｰﾌﾟの配列
Dim aparrTenpoCSVLoopDataTbl	'企業CDﾙｰﾌﾟで処理対象となる店舗CDCSVの配列
Dim apstrLoopKigyoCd			'ﾙｰﾌﾟ処理内企業CD
Dim apstrLoopTenpoCdCSV			'ﾙｰﾌﾟ処理内店舗CDCSV
Dim apintKigyoCdLoopCnt			'企業CDﾙｰﾌﾟの件数

'データ抽出用
Dim agvalTblData()		'検索結果データ
Dim agvalTblCnt			'検索結果件数
Dim agIdx
'配列の添字
Const T_COL_KIGYO_CD  = 0		' 企業名称
Const T_COL_TENPO_CD  = 1		' 店舗CD
Const T_COL_TENKO     = 2		' 天候
Const T_COL_Y_KYAKUSU = 3		' 予算客数
Const T_COL_Y_URIAGE  = 4		' 予算売上
Const T_COL_J_KYAKUSU = 5		' 実績客数
Const T_COL_J_URIAGE  = 6		' 実績売上

'ワーク作成用
Dim agvalWorkTbl()				
Dim agWorkIdx
'配列の添字
Const COL_TENKO         = 0		' 天候
Const COL_TENKI         = 1		' 天気
Const COL_NISSU         = 2		' 日数
Const COL_Y_NISSU       = 3		' 予算日数
Const COL_NISSUHI       = 4		' 日数構成比
Const COL_Y_KYAKUSU     = 5		' 予算客数
Const COL_Y_KYAKUHI     = 6		' 予算客数構成比
Const COL_Y_HEIKINKYAKU = 7		' 予算平均客数
Const COL_Y_KYAKUTANKA  = 8		' 予算客単価
Const COL_Y_URIAGE      = 9		' 予算売上
Const COL_Y_URIAGEHI    = 10	' 予算売上構成比
Const COL_Y_HEIKINURI   = 11	' 予算平均売上
Const COL_J_KYAKUSU     = 12	' 実績客数
Const COL_J_KYAKUHI     = 13	' 実績客数構成比
Const COL_J_HEIKINKYAKU = 14	' 実績平均客数
Const COL_KYAKU_YOSANHI = 15	' 客数予算比
Const COL_J_KYAKUTANKA  = 16	' 実績客単価
Const COL_J_URIAGE      = 17 	' 実績売上
Const COL_J_URIAGEHI    = 18	' 実績売上構成比
Const COL_J_HEIKINURI   = 19	' 実績平均売上
Const COL_URI_YOSANHI   = 20	' 売上予算比
 
'プログレスバー
Dim agProgcnt
Dim agProgval

	call Main

Sub Main()
'************************************************************************
'*  関数名　　: Sub asMain() 
'*  版数　　　: 001
'*  機能概要　: メイン処理
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2007/08/16 Rev 7.8.16 新規作成  by 大庭
'************************************************************************
	Dim xIdx				'ﾙｰﾌﾟｶｳﾝﾀ
	Dim xOldTenpoCd
	Dim xFlg            'データ存在チェック用フラグ

	'セッションチェック
	if not cfSessionChk then exit sub

	agstrSessionID = Request("hidSessionId")	'ｾｯｼｮﾝID
	agstrUserID	   = Request("hidUserId")		'ﾕｰｻﾞｰID
	agintTenpoKbn  = Request("hidTenpoKbn")     '店舗区分
	agstrDateTime  = cfSetDatetime			    '現在日時
	agstrPrcID     = Session("PROCID")   'GAR640;通常 GAR641;FCｼﾞｰ GAR642;FCｻﾞｰ GAR643;SVR
	agstrKigyoCd   = Trim(CStr(Session("wk_ComCD")))				'企業CD
	agstrTenpoCd   = Trim(CStr(Session("wk_BrcCD")))				'店舗CD
	agstrKigyoKbn  = Trim(CStr(Session("wk_ComType")))				'企業区分
	
	call csSetPGSTATUS_H()
	apcntStatus = 20

	'データベース接続
	if not cfConnectDatabase then
		call asMsgHTML("処理がタイムアウトになりました","時間をおいて再度実行してください")
		exit sub
	end if

	' 操作監視履歴に開始を記録
	if PG_KANSHI = "ON" then
		call cfSrchWriteLog(false, agstrDateTime)
	end If
	
	' ラジオボタン値より 総売上/純売上 税抜/税込　を取得
	if Request("rdoUriage") = 0 then
		if Request("rdoZei") = 0 then
			agstrUriZeiKbn = "総売(税抜)" 
		else
			agstrUriZeiKbn = "総売(税込)" 
		end if
	else
		if Request("rdoZei") = 0 then
			agstrUriZeiKbn = "純売(税抜)" 
		else
			agstrUriZeiKbn = "純売(税込)" 
		end if
	end if

	'改頁キー 取得
	agstrNewPage   = Request("rdoNewPage")
	
	'抽出範囲取得（yyyy/mm/dd）
	agstrFromDate  = Cstr(Request("selHizuke_StartY")) & "/" & _
				     right("0"& Cstr(Request("selHizuke_StartM")),2) & "/" & _
				     right("0"& Cstr(Request("selHizuke_StartD")),2)
	agstrToDate    = Cstr(Request("selHizuke_EndY")) & "/" & _
				     right("0"& Cstr(Request("selHizuke_EndM")),2) & "/" & _
				     right("0"& Cstr(Request("selHizuke_EndD")),2)
	'抽出範囲取得(ワーク出力用 yyyy年mm月dd日～yyyy年mm月dd日)
	agstrFromToDate = left(agstrFromDate,4) & "年" & mid(agstrFromDate,6,2) & "月" & right(agstrFromDate,2) & "日～" & _
					  left(agstrToDate,4) & "年" & mid(agstrToDate,6,2) & "月" & right(agstrToDate,2) & "日"
		

	aplngKigyoCd   = Session("wk_ComCD")
	apstrTenpoCd   = Request("selTenpo")
	
	
	'----------------------------------------------
	'　処理対象企業、店舗の設定
	'----------------------------------------------
	If Not afSetOutputKigyoTenpo() Then
		Call asMsgHTML("処理対象企業、店舗の設定エラー","")
		Exit Sub
	End If

	'出力対象企業の設定
'	call asSetOutputKigyo

		'☆☆☆☆　Status表示　☆☆☆☆
			call csSetPGSTATUS_Bar(2)
		'☆☆☆☆　Status表示　☆☆☆☆

 	'１企業ずづ処理実行
	xFlg = false
	For xIdx = 0 To (apintKigyoCdLoopCnt - 1)

			
		'処理対象企業CD、店舗CDのセット
		apstrLoopKigyoCd    = aparrKigyoLoopDataTbl(xIdx)
		apstrLoopTenpoCdCSV = aparrTenpoCSVLoopDataTbl(xIdx)

		'処理対象店舗がある場合のみ以降の処理を行う
		If apstrLoopTenpoCdCSV <> "" Then		
			'対象データ取得
			select case afGetData(apstrLoopKigyoCd)
			case SQL_NG			'エラー時処理を抜ける
				exit sub
			case SQL_DATA_NONE  'データ無し･･･次の企業へ
			case SQL_SUCCESS    '成功
			
				redim agvalWorkTbl(20,6)
				xOldTenpoCd = agvalTblData(T_COL_TENPO_CD,0)
							
				'抽出対象データ分ループ
				for agIdx = 0 to agvalTblCnt - 1	
					'===店舗CDブレイク===	
					if CInt(xOldTenpoCd) <> CInt(agvalTblData(T_COL_TENPO_CD,agIdx)) then
						call asCalData			'構成比、平均値等の計算
						if not afInsWork(apstrLoopKigyoCd,xOldTenpoCd) then
							'SVA_天気別売上情報に出力
							call asMsgHTML("処理がタイムアウトになりました","時間をおいて再度実行してください")
							exit sub
						end if
						redim agvalWorkTbl(20,6)
						xOldTenpoCd = agvalTblData(T_COL_TENPO_CD,agIdx)
					end if
				
					'===ブレイクするまで===取得データを集計
					call asAddData()
				next
		
				'==終了処理==
				'構成比、平均値等の計算
				call asCalData				
				'SVA_天気別売上情報に出力
				if not afInsWork(apstrLoopKigyoCd,agvalTblData(T_COL_TENPO_CD,agvalTblCnt-1))	then
					call asMsgHTML("処理がタイムアウトになりました","時間をおいて再度実行してください")
					exit sub
				end if
				xFlg = true 'データ有		
			end select
		end if
	next

	'1件も該当データがなかった場合
	if xFlg = false then 
		if PG_KANSHI = "ON" then
			' 操作監視履歴意終了を出力
			call cfSrchWriteEndLog(false, agstrDateTime)
		end If
		call asMsgHTML("検索データはありませんでした","")
		exit sub
	end if

		'帳票出力用項目の更新
	if Not(afUpdWK()) then
 		call asMsgHTML("ワーク企業情報更新できませんでした","")
		exit sub
	end if
		
	'レポート表示
	'call afOpenRpt
	if Not(afOpenRpt()) then
 		call asMsgHTML("レポート作成できませんでした","")
		exit sub
	end if
	

end sub
%>
<%
Function afGetData(ByRef xKigyoRcv)
'************************************************************************
'*  関数名　　: Function afGetData
'*  版数　　　: 001
'*  機能概要　: 処理対象のデータを取得
'*  引数　　　: 無し
'*  戻り値　　: SQL_DATA_NONE ﾃﾞｰﾀ無し,SQL_NG 異常終了 SQL_SUCCESS 成功
'*  備考　　　:
'*  更新履歴　: 2007/08/16 Rev 7.8.16 新規作成  by 大庭
'*            : 2009/04/01 Rev 9.4.1 まれにエラーとなるバグ修正※SQLにORDER BY区追加 by M.Iiduka
'*            : 2010/02/14 Rev 10.2.14 SVF対応 BY区追加 by 樋野
'************************************************************************
Dim xSql 
Dim xTenpoCd
Dim xFromDate
Dim xToDate
Dim xTenpo
Dim xIdx

	xSql = "select  A_日別売上F.企業CD,"
	xSql = xSql & " A_日別売上F.店舗CD,"
	xSql = xSql & " 天候,"
	xSql = xSql & " A_日別売上予算F.客数 as 予算客数,"
	xSql = xSql & " A_日別売上予算F.金額 as 予算売上,"
	xSql = xSql & " A_日別売上F.客数 as 実績客数,"
	select case agstrUriZeiKbn
	case "総売(税抜)"
			xSql = xSql & " 総売上 as 実績売上"	
	case "総売(税込)"               
			xSql = xSql & " 総売上 + 消費税 as 実績売上"
	case "純売(税抜)"
			xSql = xSql & " 純売上 as 実績売上"
	case "純売(税込)"
			xSql = xSql & " 純売上 + 消費税 as 実績売上"
	end select
	xSql = xSql & " from A_日別売上F"
	xSql = xSql & " left join A_日別売上予算F"
	xSql = xSql & "    on  A_日別売上F.企業CD = A_日別売上予算F.企業CD"
	xSql = xSql & "    and A_日別売上F.店舗CD = A_日別売上予算F.店舗CD"
	xSql = xSql & "    and A_日別売上F.売上日 = A_日別売上予算F.売上日"
	xSql = xSql & " where A_日別売上F.企業CD = " & xKigyoRcv 
	xSql = xSql & "   and A_日別売上F.店舗CD in ( " & apstrLoopTenpoCdCSV & ")"
	xSql = xSql & " and A_日別売上F.売上日 between '" & agstrFromDate &"' and '" & agstrToDate & "'"
	xSql = xSql & " order by 1,2 "
	select case cfMkArraySearchData(xSql, agvalTblCnt, agvalTblData, False)
		case SQL_NG
			call asMsgHTML("処理がタイムアウトになりました","時間をおいて再度実行してください")
			call csOutputLogTxt(err.number, "afGetData(crw.asp):" & err.Description & "【SQL】" & xSql, "Error","gar640")
			afGetData = SQL_NG
			exit function
		case SQL_DATA_NONE
			afGetData = SQL_DATA_NONE
			exit function
		case SQL_SUCCESS
			afGetData = SQL_SUCCESS
	end select
	
		'☆☆☆☆　Status表示　☆☆☆☆
			call csSetPGSTATUS_Bar(2)
		'☆☆☆☆　Status表示　☆☆☆☆
	
end function
%>

<%
Function afSetOutputKigyoTenpo()
'************************************************************************
'*  関数名　　: Function afSetOutputKigyoTenpo() 
'*  版数　　　: 001
'*  機能概要　: 出力対象企業/店舗の設定
'*  引数　　　: 無し
'*  戻り値　　: True:成功 False:失敗
'*  備考　　　:
'*  更新履歴　: 2010/02/14 Ver 001 版数を001とする by 樋野
'************************************************************************
	Dim xSql
	Dim xIdx
	Dim xJdx
	Dim xintTempCnt
	Dim xarrTempTbl()
	Dim xarrTempTenpos
	Dim xstrReqSelKigyoCSV	'前画面選択企業CDのCSV
	Dim xstrReqSelTenpoCSV	'前画面選択店舗CDのCSV(ｼﾞｰｻﾞｰSVRの場合は企業CD+店舗CD)
	
On Error Resume Next
	
	afSetOutputKigyoTenpo = False
	
	'合計出力フラグ、店舗選択フラグを初期化
	apblnFlgOutputSumKigyo   = False
	apblnFlgOutputSumTenpo   = False
	apblnFlgTenpoNoSelect    = False
	apblnFlgTenpoMultiSelect = False
	
	
	xstrReqSelKigyoCSV = Replace(CStr(Request("selKigyoList")), " ", "")
	If (Trim(CStr(Request("selTenpo"))) = "") Then		'店舗ログイン	
		xstrReqSelTenpoCSV = Session("wk_BrcCD")
	Else
		xstrReqSelTenpoCSV = Replace(CStr(Request("selTenpo")), " ", "")
	End If
		
	'店舗選択無しの場合、全店舗分のCSV文字列を取得する
		If InStr(apstrTenpoCd, "NOSELECT") <> 0 Then
		apblnFlgTenpoNoSelect  = True
		If Not cfGetTenpoCSV(aplngKigyoCd, Session("LogonId"), 0, Right(Session("PROCID"),1), xstrReqSelTenpoCSV, True, True, "", False) Then
			Call csOutputLogTxt(err.number, "asMain(crw.asp):店舗CSV取得ｴﾗｰ", "Error", "gar640")
			apintError = SQL_NG
			Exit Function
		End If
	Else
		apblnFlgTenpoNoSelect    = False
		apblnFlgTenpoMultiSelect = (InStr(xstrReqSelTenpoCSV, ",") <> 0)
		'各コードをｼﾝｸﾞﾙｸｫｰﾄで囲う(SQL実行時のｵｰﾊﾞｰﾌﾛｰ回避のため)
		xstrReqSelTenpoCSV = "'" & Replace(xstrReqSelTenpoCSV, ",", "','") & "'"
	End If
	
	'表示対象企業・店舗取得
	xSql = ""
	xSql = xSql & "SELECT M_企業.企業CD"
	xSql = xSql & "     , M_店舗.店舗CD"
	xSql = xSql & "  FROM M_企業"
	xSql = xSql & " INNER JOIN"
	xSql = xSql & "       M_店舗"
	xSql = xSql & "    ON M_企業.企業CD = M_店舗.企業CD"
	xSql = xSql & " WHERE 1 = 1"
	Select Case Right(Session("PROCID"), 1)
		Case "0"	'★通常機能
			xSql = xSql & "  AND M_企業.企業CD = " & xstrReqSelKigyoCSV
			xSql = xSql & "  AND M_店舗.店舗CD IN (" & xstrReqSelTenpoCSV & ")"
		Case "1","2"	'★ｼﾞｰ/ｻﾞｰ機能
			If xstrReqSelKigyoCSV <> "0" Then
				'企業選択が有る場合
				xSql = xSql & "  AND M_企業.企業CD = " & xstrReqSelKigyoCSV
			End If
			xSql = xSql & " AND Convert(Numeric,  Right('0000000' + Convert(Varchar, M_店舗.企業CD) ,8)"
			xSql = xSql & "                       + Right('000' + Convert(Varchar, M_店舗.店舗CD), 4) ) IN (" & xstrReqSelTenpoCSV & ")"
		Case "3"	'★SVR機能
			xSql = xSql & " AND Convert(Numeric,  Right('0000000' + Convert(Varchar, M_店舗.企業CD) ,8)"
			xSql = xSql & "                       + Right('000' + Convert(Varchar, M_店舗.店舗CD), 4) ) IN (" & xstrReqSelTenpoCSV & ")"
	End Select
	xSql = xSql & " ORDER BY"
	xSql = xSql & "       M_企業.企業CD"
	'SQL実行
	Select Case cfMkArraySearchData(xSql, xintTempCnt, xarrTempTbl, False)	
		Case SQL_NG
			Call csOutputLogTxt(err.number, "afSetOutputKigyoTenpo(crw.asp):" & err.Description & "【SQL】" & xSql, "Error", "gar640")
			apintErrCd = 99
			Exit Function
		Case SQL_DATA_NONE,SQL_DATA_DEL
			apintErrCd = 0
			Exit Function
	End Select
	
	'取得データを企業別に分類しながら配列にセット
	apintKigyoCdLoopCnt = 0
	For xIdx = 0 To (xintTempCnt - 1)
		If xIdx = 0 Then
			'初回時、データセット
			Redim aparrKigyoLoopDataTbl(0)
			Redim aparrTenpoCSVLoopDataTbl(0)
			apintKigyoCdLoopCnt = 1
			aparrKigyoLoopDataTbl(0)    = Trim(CStr(xarrTempTbl(0, 0)))
			aparrTenpoCSVLoopDataTbl(0) = Trim(CStr(xarrTempTbl(1, 0)))
		Else
			'２回目以降、企業ブレイクを監視
			If Trim(CStr(xarrTempTbl(0, xIdx - 1))) <> Trim(CStr(xarrTempTbl(0, xIdx))) Then
				'企業か業態のブレイク時、新たな配列を確保
				Redim Preserve aparrKigyoLoopDataTbl(apintKigyoCdLoopCnt)
				Redim Preserve aparrTenpoCSVLoopDataTbl(apintKigyoCdLoopCnt)
				aparrKigyoLoopDataTbl(apintKigyoCdLoopCnt)    = Trim(CStr(xarrTempTbl(0, xIdx)))
				aparrTenpoCSVLoopDataTbl(apintKigyoCdLoopCnt) = Trim(CStr(xarrTempTbl(1, xIdx)))
				apintKigyoCdLoopCnt = apintKigyoCdLoopCnt + 1
			Else
				'同一企業の場合、店舗CDを追加
				aparrTenpoCSVLoopDataTbl(apintKigyoCdLoopCnt - 1) = aparrTenpoCSVLoopDataTbl(apintKigyoCdLoopCnt - 1) & "," & Trim(CStr(xarrTempTbl(1, xIdx)))
			End If
		End If
	Next
	
	afSetOutputKigyoTenpo = True
End Function
%>

<%
sub asAddData()
'************************************************************************
'*  関数名　　: sub asAddData
'*  版数　　　: 001
'*  機能概要　: 取得データを集計
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2007/08/16 Rev 7.8.16 新規作成  by 大庭
'************************************************************************

Dim xLowIdx '行IDX
	
	'天候を行Idxに使用
	xLowIdx = agvalTblData(T_COL_TENKO,agIdx)

	'日数
	agvalWorkTbl(COL_NISSU,xLowIdx) = agvalWorkTbl(COL_NISSU,xLowIdx) + 1 
	agvalWorkTbl(COL_NISSU,6) = agvalWorkTbl(COL_NISSU,6) + 1  '合計
	'予算日数
	if agvalTblData(T_COL_Y_KYAKUSU, agIdx) <> "" then
		agvalWorkTbl(COL_Y_NISSU,xLowIdx) = agvalWorkTbl(COL_Y_NISSU,xLowIdx) + 1
		agvalWorkTbl(COL_Y_NISSU,6) = agvalWorkTbl(COL_Y_NISSU,6) + 1 '合計
	end if
	'予算客数
	if agvalTblData(T_COL_Y_KYAKUSU, agIdx) <> "" then
		agvalWorkTbl(COL_Y_KYAKUSU,xLowIdx) = ccur(agvalWorkTbl(COL_Y_KYAKUSU,xLowIdx)) + ccur(agvalTblData(T_COL_Y_KYAKUSU,agIdx))
		agvalWorkTbl(COL_Y_KYAKUSU,6) = ccur(agvalWorkTbl(COL_Y_KYAKUSU,6)) + ccur(agvalTblData(T_COL_Y_KYAKUSU,agIdx))
	end if
	'予算売上
	if agvalTblData(T_COL_Y_URIAGE, agIdx) <> "" then	
		agvalWorkTbl(COL_Y_URIAGE,xLowIdx) = ccur(agvalWorkTbl(COL_Y_URIAGE,xLowIdx)) + ccur(agvalTblData(T_COL_Y_URIAGE,agIdx))
		agvalWorkTbl(COL_Y_URIAGE,6) = ccur(agvalWorkTbl(COL_Y_URIAGE,6)) + ccur(agvalTblData(T_COL_Y_URIAGE,agIdx))
	end if
	'実績客数
	if agvalTblData(T_COL_J_KYAKUSU,agIdx) <> "" then
		agvalWorkTbl(COL_J_KYAKUSU,xLowIdx) = ccur(agvalWorkTbl(COL_J_KYAKUSU,xLowIdx)) + ccur(agvalTblData(T_COL_J_KYAKUSU,agIdx))
		agvalWorkTbl(COL_J_KYAKUSU,6) = ccur(agvalWorkTbl(COL_J_KYAKUSU,6)) + ccur(agvalTblData(T_COL_J_KYAKUSU,agIdx))
	end if
	'実績売上
	if agvalTblData(T_COL_J_URIAGE,agIdx) <> "" then
		agvalWorkTbl(COL_J_URIAGE,xLowIdx) = ccur(agvalWorkTbl(COL_J_URIAGE,xLowIdx)) + ccur(agvalTblData(T_COL_J_URIAGE,agIdx))
		agvalWorkTbl(COL_J_URIAGE,6) = ccur(agvalWorkTbl(COL_J_URIAGE,6)) + ccur(agvalTblData(T_COL_J_URIAGE,agIdx))	
	end if
end sub
%>
<%
sub asCalData()
'************************************************************************
'*  関数名　　: sub asCalData
'*  版数　　　: 001
'*  機能概要　: 集計データより構成比、客単価、平均等を計算
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2007/08/16 Rev 7.8.16 新規作成  by 大庭
'************************************************************************

Dim xIdx '行IDX
	
	for xIdx = 0 to 5    '(未入力,晴,曇,雨,雪,その他)
		' 日数構成比 
		if ccur(agvalWorkTbl(COL_NISSU,6)) <> 0 then
			agvalWorkTbl(COL_NISSUHI,xIdx) = _
			FormatNumber(ccur(agvalWorkTbl(COL_NISSU,xIdx)) / ccur(agvalWorkTbl(COL_NISSU,6)),3,,,0)
		end if
		' 予算客数構成比
		if ccur(agvalWorkTbl(COL_Y_KYAKUSU,6)) <> 0 then
			agvalWorkTbl(COL_Y_KYAKUHI,xIdx) = _
			FormatNumber(ccur(agvalWorkTbl(COL_Y_KYAKUSU,xIdx)) / ccur(agvalWorkTbl(COL_Y_KYAKUSU,6)),3,,,0)
		end if 
		' 予算平均客数 (予算客数/予算日数)
		if ccur(agvalWorkTbl(COL_Y_NISSU,xIdx))  <> 0 then
			agvalWorkTbl(COL_Y_HEIKINKYAKU,xIdx) = _
			FormatNumber(ccur(agvalWorkTbl(COL_Y_KYAKUSU,xIdx)) / ccur(agvalWorkTbl(COL_Y_NISSU,xIdx)),0,,,0) 
		end if 
		' 予算客単価 　(予算売上/予算客数)
		if ccur(agvalWorkTbl(COL_Y_KYAKUSU,xIdx))  <> 0 then
			agvalWorkTbl(COL_Y_KYAKUTANKA,xIdx) = _
			FormatNumber(ccur(agvalWorkTbl(COL_Y_URIAGE,xIdx)) / ccur(agvalWorkTbl(COL_Y_KYAKUSU,xIdx)),0,,,0) 
		end if 
		' 予算売上構成比 
		if ccur(agvalWorkTbl(COL_Y_URIAGE,6))  <> 0 then
			agvalWorkTbl(COL_Y_URIAGEHI,xIdx) = _
			FormatNumber(ccur(agvalWorkTbl(COL_Y_URIAGE,xIdx)) /  ccur(agvalWorkTbl(COL_Y_URIAGE,6)),3,,,0) 
		end if 
		' 予算平均売上 (予算売上/予算日数)
		if ccur(agvalWorkTbl(COL_Y_NISSU,xIdx))  <> 0 then
			agvalWorkTbl(COL_Y_HEIKINURI,xIdx) = _
			FormatNumber(ccur(agvalWorkTbl(COL_Y_URIAGE,xIdx)) / ccur(agvalWorkTbl(COL_Y_NISSU,xIdx)),0,,,0)  
		end if 
		' 実績客数構成比
		if ccur(agvalWorkTbl(COL_J_KYAKUSU,6))  <> 0 then
			agvalWorkTbl(COL_J_KYAKUHI,xIdx) = _
			FormatNumber(ccur(agvalWorkTbl(COL_J_KYAKUSU,xIdx)) /  ccur(agvalWorkTbl(COL_J_KYAKUSU,6)),3,,,0)  
		end if 
		' 実績平均客数 (実績客数/日数)
		if ccur(agvalWorkTbl(COL_NISSU,xIdx))  <> 0 then
			agvalWorkTbl(COL_J_HEIKINKYAKU,xIdx) = _
			FormatNumber(ccur(agvalWorkTbl(COL_J_KYAKUSU,xIdx))  / ccur(agvalWorkTbl(COL_NISSU,xIdx)),0,,,0) 
		end if 
		' 客数予算比 　(実績客数/予算客数)
		if ccur(agvalWorkTbl(COL_Y_KYAKUSU,xIdx))  <> 0 then
			agvalWorkTbl(COL_KYAKU_YOSANHI,xIdx) = _
			FormatNumber(ccur(agvalWorkTbl(COL_J_KYAKUSU,xIdx))  / ccur(agvalWorkTbl(COL_Y_KYAKUSU,xIdx)),3,,,0)   
		end if 
		' 実績客単価 　(実績売上/実績客数)
		if ccur(agvalWorkTbl(COL_J_KYAKUSU,xIdx))  <> 0 then
			agvalWorkTbl(COL_J_KYAKUTANKA,xIdx) = _
			FormatNumber(ccur(agvalWorkTbl(COL_J_URIAGE,xIdx))  / ccur(agvalWorkTbl(COL_J_KYAKUSU,xIdx)),0,,,0) 
		end if 
		' 実績売上構成比 
		if ccur(agvalWorkTbl(COL_J_URIAGE,6))  <> 0 then
			agvalWorkTbl(COL_J_URIAGEHI,xIdx) = _
			FormatNumber(ccur(agvalWorkTbl(COL_J_URIAGE,xIdx))  /  ccur(agvalWorkTbl(COL_J_URIAGE,6)),3,,,0)   
		end if 
		' 実績平均売上 (実績客数/日数)
		if ccur(agvalWorkTbl(COL_NISSU,xIdx))  <> 0 then
			agvalWorkTbl(COL_J_HEIKINURI,xIdx) = _
			FormatNumber(ccur(agvalWorkTbl(COL_J_URIAGE,xIdx))  / ccur(agvalWorkTbl(COL_NISSU,xIdx)),0,,,0) 
		end if 
		' 売上予算比   (実績売上/予算売上) 
		if ccur(agvalWorkTbl(COL_Y_URIAGE,xIdx))  <> 0 then
			agvalWorkTbl(COL_URI_YOSANHI,xIdx) = _
			FormatNumber(ccur(agvalWorkTbl(COL_J_URIAGE,xIdx))  / ccur(agvalWorkTbl(COL_Y_URIAGE,xIdx)),3,,,0) 
		end if 
	next
	
end sub
%>
<%
function afInsWork(xKigyoRcv,xTenpoCd)
'************************************************************************
'*  関数名　　: afInsWork
'*  版数　　　: 001
'*  機能概要　: ワーク挿入
'*  引数　　　: 無し
'*  戻り値　　: True:成功,False:失敗
'*  備考　　　:
'*  更新履歴　: 2007/08/16 Rev 7.8.16 新規作成  by 大庭
'*            : 2010/02/10 Rev 10.2.10 SVF対応  by 樋野
'************************************************************************
	Dim xSql
	Dim xIdx
	Dim xJdx
	Dim xFCKigyoCd	'FC企業CD
	Dim xTenko		'天候
	Dim xTenki		'天気
	Dim xCnt        '処理件数

	afInsWork = false

	on error resume next
	
	'FC企業CD
	if agstrPrcID = "GAR641" or agstrPrcID = "GAR642" then 
		xFCKigyoCd = Request("hidKigyoCd")
	else
		xFCKigyoCd = 0
	end if
	
		for xIdx = 0 to 5	'(未入力,晴,曇,雨,雪,その他)
	
		if agvalWorkTbl(COL_NISSU,xIdx) <> "" then '日数が0件の場合出力しない
	
			xSql = "insert into SVA_天気別売上状況 ( "
			xSql = xSql & " SESSIONID, 作成日時, 企業CD, 企業CDL, 企業名称L, 店舗CD, 店舗名称,"
			xSql = xSql & " 企業名称R, 天候, 天気, 日数, 予算日数, 日数構成比, "
			xSql = xSql & " 予算客数, 予算客数構成比,  予算平均客数, 予算客単価, "
			xSql = xSql & " 予算売上, 予算売上構成比, 予算平均売上, "
			xSql = xSql & " 実績客数, 実績客数構成比, 実績平均客数, 客数予算比, "
			xSql = xSql & " 実績客単価, 実績売上, 実績売上構成比, 実績平均売上, "
			xSql = xSql & " 売上予算比, 改頁Key, 出力条件, 対象期間) "
			xSql = xSql & " select '" & agstrSessionID & "', '" & agstrDateTime & "', "
			xSql = xSql &   xKigyoRcv & "," 
			xSql = xSql &   xKigyoRcv & ", M_企業.企業略称 as 企業名称L, "	
			xSql = xSql &   xTenpoCd & ", M_店舗.店舗名称, "
			xSql = xSql &  "M_企業.企業略称 as 企業名称R, "
			'天候，天気
			select case  xIdx
			case 0
				xSql = xSql & " 6, '未入力', "
			case 1
				xSql = xSql & " 1, '晴', "
			case 2
				xSql = xSql & " 2, '曇', "
			case 3
				xSql = xSql & " 3, '雨', "
			case 4
				xSql = xSql & " 4, '雪', "
			case 5
				xSql = xSql & " 5, 'その他', "
			end select

			xSql = xSql & agvalWorkTbl(COL_NISSU,xIdx) & ", "		'日数
			if agvalWorkTbl(COL_Y_NISSU,xIdx) <> "" then			'予算日数
				xSql = xSql & agvalWorkTbl(COL_Y_NISSU,xIdx) & ", "
			else
				xSql = xSql & " 0, "
			end if 
			xSql = xSql & agvalWorkTbl(COL_NISSUHI,xIdx) & ", "		'日数構成比
			if agvalWorkTbl(COL_Y_KYAKUSU,xIdx) <> "" then			'予算客数
				xSql = xSql & agvalWorkTbl(COL_Y_KYAKUSU,xIdx) & ", "
			else
				xSql = xSql & " 0, "
			end if
			if agvalWorkTbl(COL_Y_KYAKUHI,xIdx) <> "" then			'予算客数構成比
				xSql = xSql & agvalWorkTbl(COL_Y_KYAKUHI,xIdx) & ", "
			else
				xSql = xSql & " 0, "
			end if			
			if agvalWorkTbl(COL_Y_HEIKINKYAKU,xIdx) <> "" then		'予算平均客数
				xSql = xSql & agvalWorkTbl(COL_Y_HEIKINKYAKU,xIdx) & ", "
			else
				xSql = xSql & " 0, "
			end if
			if agvalWorkTbl(COL_Y_KYAKUTANKA,xIdx) <> "" then		'予算客単価
				xSql = xSql & agvalWorkTbl(COL_Y_KYAKUTANKA,xIdx) & ", "
			else
				xSql = xSql & " 0, "
			end if
			if agvalWorkTbl(COL_Y_URIAGE,xIdx) <> "" then			'予算売上
				xSql = xSql & agvalWorkTbl(COL_Y_URIAGE,xIdx) & ", "
			else
				xSql = xSql & " 0, "
			end if
			if agvalWorkTbl(COL_Y_URIAGEHI,xIdx) <> "" then			'予算売上構成比
				xSql = xSql & agvalWorkTbl(COL_Y_URIAGEHI,xIdx) & ", "
			else
				xSql = xSql & " 0, "
			end if			
			if agvalWorkTbl(COL_Y_HEIKINURI,xIdx) <> "" then		'予算平均売上
				xSql = xSql & agvalWorkTbl(COL_Y_HEIKINURI,xIdx) & ", "
			else
				xSql = xSql & " 0, "
			end if						
			if agvalWorkTbl(COL_J_KYAKUSU,xIdx) <> "" then			'実績客数
				xSql = xSql & agvalWorkTbl(COL_J_KYAKUSU,xIdx) & ", "
			else
				xSql = xSql & " 0, "
			end if				
			if agvalWorkTbl(COL_J_KYAKUHI,xIdx) <> "" then			'実績客数構成比
				xSql = xSql & agvalWorkTbl(COL_J_KYAKUHI,xIdx) & ", "
			else
				xSql = xSql & " 0, "
			end if				
			if agvalWorkTbl(COL_J_HEIKINKYAKU,xIdx) <> "" then		'実績平均客数
				xSql = xSql & agvalWorkTbl(COL_J_HEIKINKYAKU,xIdx) & ", "
			else
				xSql = xSql & " 0, "
			end if					
			if agvalWorkTbl(COL_KYAKU_YOSANHI,xIdx) <> "" then		'客数予算比
				xSql = xSql & agvalWorkTbl(COL_KYAKU_YOSANHI,xIdx) & ", "
			else
				xSql = xSql & " 0, "
			end if					
			if agvalWorkTbl(COL_J_KYAKUTANKA,xIdx) <> "" then		'実績客単価
				xSql = xSql & agvalWorkTbl(COL_J_KYAKUTANKA,xIdx) & ", "
			else
				xSql = xSql & " 0, "
			end if					
			if agvalWorkTbl(COL_J_URIAGE,xIdx) <> "" then			'実績売上
				xSql = xSql & agvalWorkTbl(COL_J_URIAGE,xIdx) & ", "
			else
				xSql = xSql & " 0, "
			end if				
			if agvalWorkTbl(COL_J_URIAGEHI,xIdx) <> "" then			'実績売上構成比
				xSql = xSql & agvalWorkTbl(COL_J_URIAGEHI,xIdx) & ", "
			else
				xSql = xSql & " 0, "
			end if					
			if agvalWorkTbl(COL_J_HEIKINURI,xIdx) <> "" then		'実績平均売上
				xSql = xSql & agvalWorkTbl(COL_J_HEIKINURI,xIdx) & ", "
			else
				xSql = xSql & " 0, "
			end if				
			if agvalWorkTbl(COL_URI_YOSANHI,xIdx) <> "" then		'売上予算比
				xSql = xSql & agvalWorkTbl(COL_URI_YOSANHI,xIdx) & ", "
			else
				xSql = xSql & " 0, "
			end if
			xSql = xSql & "'" & xNewPageKey & "', "					'改頁Key 
			xSql = xSql & "'" & agstrUriZeiKbn & "', "				'出力条件 
			xSql = xSql & "'" & agstrFromToDate & "' "				'対象期間 	
			xSql = xSql & " FROM ( SELECT 企業CD, 企業略称 FROM M_企業 WHERE 企業CD = " & xKigyoRcv &") AS M_企業"
			xSql = xSql & " left join M_店舗 on M_企業.企業CD = M_店舗.企業CD and M_店舗.店舗CD = " &  xTenpoCd
			xSql = xSql & " left join M_企業 as M_企業FC on M_企業FC.企業CD = " & xFCKigyoCd		
	
			'Sql実行
			objConn.execute xSql,xCnt
			'エラー
			if err<>0 then
				call csOutputLogTxt(err.number, "afInsWork(crw.asp):" & err.Description & "【SQL】" & xSql, "Error","gar640")
				exit Function
			end if	
		end if
	
	next
	
		'☆☆☆☆　Status表示　☆☆☆☆
			call csSetPGSTATUS_Bar(2)
		'☆☆☆☆　Status表示　☆☆☆☆
	
	afInsWork = true
	
end function
%>
<%
function afUpdWK()
'************************************************************************
'*  関数名　　: function afUpdWK() 
'*  版数　　　: 001
'*  機能概要　: 帳票出力用項目の更新
'*  引数　　　: 無し
'*  戻り値　　: True:成功,False:失敗
'*  備考　　　:
'*  更新履歴　: 2010/02/10 Ver 10.2.10　SVF化対応 by 樋野
'************************************************************************
	Dim xSql
	Dim xCnt
	Dim xIdx

	Dim xstrJoinSql
	Dim xstrItemKigyoCD_L
	Dim xstrItemKigyoNM_L
	Dim xstrItemKigyoDisp_R
	Dim xstrItemTenpoNM
	Dim xlngJskTenpoCnt
	Dim xarrJskTenpoTbl()
	
	afUpdWK = False

On Error Resume Next
	
	'----------------------------------------------
	'　帳票表示設定を取得
	'----------------------------------------------
	if not cfGetRptDispConf(agstrKigyoCd, agstrTenpoCd, agstrKigyoKbn, _
							"WK_TBL", "企業CD", "店舗CD", _
							xstrJoinSql, _
							xstrItemKigyoCD_L, xstrItemKigyoNM_L , _
							xstrItemKigyoDisp_R, xstrItemTenpoNM , _
							false) then					
		'エラー
		apintError = 99
		call csOutputLogTxt(err.number, "afUpdWK(crw.asp):帳票表示設定取得エラー(" & err.Description & ")", "Error","gar640")
		exit function
	end if

	'----------------------------------------------
	'　企業情報をUPDATE
	'----------------------------------------------		
	xSql = ""	
	xSql = xSql & "UPDATE SVA_天気別売上状況 set "
	xSql = xSql & " 企業CDL=WK_企業CDL"
	xSql = xSql & ",企業名称L=WK_企業名称L"
	xSql = xSql & ",企業名称R=WK_企業名称R" 
	xSql = xSql & ",店舗名称=WK_店舗名称"
	xSql = xSql & " FROM ("
	xSql = xSql & " select "
	xSql = xSql & " SESSIONID,"
	xSql = xSql & " 作成日時,"
	xSql = xSql & " WK_TBL.企業CD,"
	xSql = xSql & " WK_TBL.店舗CD,"
	xSql = xSql & xstrItemKigyoCD_L	  & " AS WK_企業CDL"	& ","
	xSql = xSql & xstrItemKigyoNM_L   & " AS WK_企業名称L"	& ","
	xSql = xSql & xstrItemKigyoDisp_R & " AS WK_企業名称R"	& ","
	xSql = xSql & xstrItemTenpoNM     & " AS WK_店舗名称 " 
	xSql = xSql & " from SVA_天気別売上状況 WK_TBL "
	xSql = xSql & xstrJoinSql
	xSql = xSql & ") WK_TBL"

	xSql = xSql & " WHERE WK_TBL.SESSIONID=SVA_天気別売上状況.SESSIONID"
	xSql = xSql & "   and WK_TBL.作成日時= SVA_天気別売上状況.作成日時"
	xSql = xSql & "   and WK_TBL.企業CD=SVA_天気別売上状況.企業CD"
	xSql = xSql & "   and WK_TBL.店舗CD=SVA_天気別売上状況.店舗CD"
	xSql = xSql & "   and SVA_天気別売上状況.SESSIONID = '" & agstrSessionID & "'"
	xSql = xSql & "   and SVA_天気別売上状況.作成日時  = '" & agstrDateTime & "'"

	'SQL実行
	xCnt = 0
	objConn.commandtimeout = 120
	Server.ScriptTimeout = 120
	objConn.EXECUTE xSql,xCnt
		
	'エラーチェック
	if err<>0 then
		call csOutputLogTxt(err.number, "afUpdWK(crw.asp):" & err.Description & "【SQL】" & xSql, "Error","gar640")
		exit Function		
	end if
	
	afUpdWK = true
	
end function
%>
<%
function afOpenRpt()
'************************************************************************
'*  関数名　　: sub afOpenRpt() 
'*  版数　　　: 001
'*  機能概要　: レポート表示
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2007/08/16 Rev 7.8.16 新規作成  by 大庭
'*			  : 2010/02/16 Rev 10.2.10 SVF対応  by 樋野
'************************************************************************
	Dim xSql

	Dim xobjSvf
	
		'↓変数↓
	Dim apintMode
	Dim apintErrCd
	Dim apstrLayoutFileName	'帳票レイアウトファイル名
	Dim apstrSql			'SQL文
	Dim apstrOutputFileName	'出力ファイル名
	Dim xWshShell
	Dim xStrCmdLine
	
	On Error Resume Next
					
	afOpenRpt = false				
	
	'************** SVF化*************
		
	xSql = ""
	xSql = xSql & "SELECT * "
	'********  改ページ処理'
	if agstrNewPage = 0 then   '店舗単位選択有
		xSql = xSql & ", RIGHT('00000000' + CONVERT(Varchar,企業CD), 8) + RIGHT('0000' + CONVERT(Varchar,店舗CD), 4) AS 改ページキー,"	
	else
		xSql = xSql & ", RIGHT('00000000' + CONVERT(Varchar,企業CD), 8) AS 改ページキー,"	
	end if
	'ワーク抽出ＳＱＬ
	xSql = xSql & " case when 企業CD = " & request("hidKigyoCd") 
	xSql = xSql & "   then 0 " 
	xSql = xSql & "   else 企業CD end as OrderKey, "
	xSql = xSql & "'" & agstrPrcID & "' as PrcID " 
	xSql = xSql & " from SVA_天気別売上状況"
	xSql = xSql & " where SESSIONID = '" & agstrSessionID & "'"
	xSql = xSql & " and 作成日時 = '" & agstrDateTime & "'"	
	xSql = xSql & " order by OrderKey, 店舗CD "
			
	'帳票データの存在チェック
	select case csIsReportDataExist(xSql, false)
		case SQL_NG
			'SQLエラー
			call asMsgHTML("処理がタイムアウトになりました","時間をおいて再度実行してください")
			call csOutputLogTxt(err.number, "afOpenRpt(crw.asp):" & err.Description & "【SQL】" & xSql, "Error","gar640")
		case SQL_DATA_NONE
			'データ無し
			call asMsgHTML("対象のデータはありません","")
			exit function
	end select


	'帳票エンジンのオブジェクト生成												     
	Set xobjSvf = New SvfAccessor
	'レイアウトファイル名
	xobjSvf.pLayoutFileName = "gar640.xml"
	'データ抽出SQL
	xobjSvf.pSql = xSql
	
	'出力形式(ページ,日付,時間)
'	if len(Request("hidDate"))>1 then
' 		 xobjSvf.SetFormat 2,1,1
' 	else
' 		 xobjSvf.SetFormat Request("hidPage"), Request("hidDate"), Request("hidTime")
' 	end if
	xobjSvf.SetFormat Request("hidPage"), Request("hidDate"), Request("hidTime")


	'帳票出力処理実行
	fName = xobjSvf.Execute()
	bRunSuccess = (fName <> "")
	iWhichRpt = CInt(Request.QueryString("cboReport"))

	'オブジェクトの破棄
	Set xobjSvf = nothing
	
	'操作監視履歴(検索終了)
	if (bRunSuccess and PG_KANSHI="ON") then
		call cfSrchWriteEndLog(true, agstrDateTime)
	end If

'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_F()
	call csClsPGSTATUS()
'☆☆☆　Satus表示　☆☆☆☆

%>
<script language="javascript">
<!--
	CommandRedrawOK();
//-->
</script>
<%

	'帳票表示HTMLの生成
	if bRunSuccess then
		call SendActiveXHTML_PDF(false, "parent.fraCommand.afPreview();")
	else
		call SendRunReportError()
	end if
	call CloseAndCleanup()
	
	afOpenRpt = true
		
end function
%>
<%
Function afGetTaisyoTenpo(xKigyoCd)
'************************************************************************
'*  関数名　　: Function afGetTaisyoTenpo
'*  版数　　　: 001
'*  機能概要　: GAR641,642にて店舗セレクトボックス「選択無し」を選択時用
'*			　:	処理対象の店舗CDを取得
'*  引数　　　: 無し
'*  戻り値　　: True:正常 False:異常
'*  備考　　　:
'*  更新履歴　: 2007/08/16 Rev 7.8.16 新規作成  by 大庭
'************************************************************************
	Dim xSql
	Dim xCnt
	Dim xTemp()
	Dim xIdx

	afGetTaisyoTenpo = False

	xSql = "select 店舗CD from M_店舗 where "
	if agstrPrcID = "GAR641" then
		' ﾛｸﾞｲﾝ企業がFCｼﾞｰ企業
		xSql = xSql & " FCｵｰﾅｰ企業CD = " & Request("hidKigyoCd")
		xSql = xSql & " and 企業CD = " & xKigyoCd
	else' ﾛｸﾞｲﾝ企業がFCｻﾞｰ企業
		if CStr(Trim(Request("hidKigyoCd"))) <> CStr(Trim(xKigyoCd)) then
			xSql = xSql & " (FCｻﾞｰ企業CD = " & Request("hidKigyoCd") & " and 企業CD = " & xKigyoCd & ") "
		else
			xSql = xSql & " 企業CD = " & xKigyoCd
		end if 
	end if
	xSql = xSql & " group by 店舗CD order by 店舗CD "

	select case cfMkArraySearchData(xSql, xCnt, xTemp, False)
		case SQL_NG
			call asMsgHTML("処理がタイムアウトになりました","時間をおいて再度実行してください")
			call csOutputLogTxt(err.number, "afGetTaisyoTenpo(crw.asp):" & err.Description & "【SQL】" & xSql, "Error","gar640")
			exit function
		case SQL_DATA_NONE
			call asMsgHTML("処理対象の店舗がありません","")
			exit function
	end select

	for xIdx = 0 To xCnt-1
		if xIdx = 0 then 
			agAllTenpoCd = xTemp(0, xIdx)
		else
			agAllTenpoCd = agAllTenpoCd & " ," & xTemp(0, xIdx)	
		End If
	next

	afGetTaisyoTenpo = True
	Exit Function
End Function
%>

<%
Sub asMsgHTML(apstrMsg1,apstrMsg2)
'************************************************************************
'*  関数名　　: Sub asMsgHTML() 
'*  版数　　　: 001
'*  機能概要　: メッセージHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2007/08/16 Rev 7.8.16 新規作成  by 大庭
'************************************************************************

	call csClsPGSTATUS()

	'HTML作成
	%>
	<body OnLoad="CommandRedrawOK();">
	<CENTER>
	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
		<tr align="center">
			<td NOWRAP align="center">
			<center>
				<font color="red">
				<strong><%=apstrMsg1%><BR><%=apstrMsg2%>
				</strong>
				</font>
			</center>
			</td>
		</tr>
	</table>
	</CENTER>
	</BODY>
	</HTML>
<%
end sub
%>