	<%@ Language=VBScript %>
<% option explicit%>
<%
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

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = WORK_StyleSheet %>">

<script language="javascript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();

<% 'ins-sta Rev 5.4.4 by nishimura ２重クリック防止 %>
//プレビュー実行後のコマンド画面の変更処理(検索データ有り) → プレビューボタン使用可能
function CommandRedrawOK()
{
	parent.fraCommand.imgKensaku.disabled=false;
	parent.fraCommand.imgKensaku.src="../images/preview.gif";
}
<% 'ins-end Rev 5.4.4 %>

-->
</script>
<%
Const RPT_NAME = "gbr040r100.ReportServer"

Dim agvalTblData()		'検索結果データ
Dim agvalTblCnt			'検索結果データ

Dim agstrSessionID		'ｾｯｼｮﾝID
Dim agstrUserID			'ﾕｰｻﾞｰID
Dim agintKigyoCd		'企業CD
Dim agintTenpoKbn		'店舗区分（0：店舗 1:本部）
Dim agstrDateTime		'作成日時
Dim agintHizukePhase    '抽出期間区分（0:月度指定 1:日付範囲指定）

Dim agstrNengetu		'年月
Dim agstrNengetuS		'年月（FROM日付から計算した社員月度）
Dim agstrNengetuPA		'年月（FROM日付から計算したPA月度）
Dim agstrHizuke_Start   '日付範囲指定開始日
Dim agstrHizuke_End     '日付範囲指定終了日
Dim agstrDateF			'日付FROM
Dim agstrDateT			'日付TO
Dim agstrDateFPA		'日付FROM
Dim agstrDateTPA		'日付TO
Dim agstrNengetuRuikei

Dim agstrSelTenpo		'選択店舗CD
Dim agintSelTenpoCnt	'選択店舗件数
Dim agintI				'ﾙｰﾌﾟｶｳﾝﾀ
Dim agstrSQL			'SQL文
Dim agstrSysDate		'ｼｽﾃﾑ日付
Dim agstrShimebi()		'締め日
Dim aglngHasu			'端数処理

Dim agintJugyoinKbn			'社員区分
Dim agintSort
Dim agintBusyoCd			' 部署CD
Dim agintKanriKubunCd		' 管理区分CD
Dim agintHyoujiSyozoku		' 表示所属
Dim agintScreenId			' 呼出元判別用CD(1:gbr041 2:gbr042)
Dim agstrKigyoArray()		'「選択無し」選択時の処理対象企業配列

'ins-sta Rev 5.4.8 by nishimura
Dim agTankaTime()			'単価時間テーブル
Dim agintTankaTimeCnt
'配列の添字(B_勤怠F or B_勤怠締集計F)
Const COL_GYOTAI = 0		'業態CD
Const COL_TENP = 1			'店舗CD
Const COL_TEKIYOKBN = 2		'適用区分
Const COL_DATE_S = 3		'特殊日付FROM
Const COL_DATE_E = 4		'特殊日付TO
Const COL_TIME_KBN1 = 5		'単価1区分
Const COL_TIME_KBN2 = 6		'単価2区分
Const COL_TIME_KBN3 = 7		'単価3区分
Const COL_TIME_KBN4 = 8		'単価4区分
Const COL_TIME_UP1 = 9		'単価1Up幅
Const COL_TIME_UP2 = 10		'単価2Up幅
Const COL_TIME_UP3 = 11		'単価3Up幅
Const COL_TIME_UP4 = 12		'単価4Up幅
Const COL_TIME_STA1 = 13	'単価1開始時間
Const COL_TIME_STA2 = 14	'単価2開始時間
Const COL_TIME_STA3 = 15	'単価3開始時間
Const COL_TIME_STA4 = 16	'単価4開始時間
Const COL_KIHON_KBN = 17	'基本単価UP設定
Const COL_KIHON_UP = 18		'基本単価Up幅
'ワーク作成用
Dim agTenpTb()				
Dim agintTenpTbCnt
'配列の添字
Const T_COL_KIGYO_NM = 0		' 企業名称
Const T_COL_TENP_CD = 1			' 店舗CD
Const T_COL_TENP_NM = 2			' 店舗名称
Const T_COL_GYOTAI_CD = 3		' 業態CD
Const T_COL_K_SIME = 4			' 企業締年月度
Const T_COL_K_SIME_PA = 5		' 企業締年月度PA
Const T_COL_T_SIME = 6			' 店舗締年月度
Const T_COL_T_SIME_PA = 7		' 店舗締年月度PA
'ワーク作成用
Dim agWorkTb()				
Dim agintWorkTbCnt
Dim agWorkIdx
'配列の添字
Const W_COL_SYAIN_CD = 0			' 社員CD
Const W_COL_SYAIN_NM = 1			' 氏名
Const W_COL_SYAIN_KBN = 2			' 社員区分
Const W_COL_TEKIYO_KBN = 3			' 適用区分
Const W_COL_JITUDO = 4				' 実労働時間
Const W_COL_TAN1 = 5				' 単価1時間
Const W_COL_TAN2 = 6				' 単価2時間
Const W_COL_TAN3 = 7				' 単価3時間
Const W_COL_TAN4 = 8				' 単価4時間
Const W_COL_HAYADE = 9				' 早出時間
Const W_COL_ZANGYO = 10				' 残業時間
Const W_COL_SINYA = 11				' 深夜時間
Const W_COL_SINZAN = 12				' 深夜残業時間
Const W_COL_SYUKINSU = 13			' 出勤日数
Const W_COL_YUKYUSU = 14			' 有休
Const W_COL_KEKKINSU = 15			' 欠勤
Const W_COL_JINKENHI = 16			' 人件費
Const W_COL_JINKENHIKEI = 17 		' 人件費累計
Const W_COL_KIHON = 18				' 基本単価
Const W_COL_TANKA1 = 19				' 単価1
Const W_COL_TANKA2 = 20				' 単価2
Const W_COL_TANKA3 = 21				' 単価3
Const W_COL_TANKA4 = 22				' 単価4
Const W_COL_S_TANKIA_DATE = 23		' 新単価開始日
Const W_COL_S_KIHON = 24			' 新基本単価
Const W_COL_S_TANKA1 = 25			' 新単価1
Const W_COL_S_TANKA2 = 26			' 新単価2
Const W_COL_S_TANKA3 = 27			' 新単価3
Const W_COL_S_TANKA4 = 28			' 新単価4
Const W_COL_BUSYO_CD = 29			' 部署CD
Const W_COL_BUSYO_NM = 30			' 部署名称
Const W_COL_KANRI_CD = 31			' 管理区分CD
Const W_COL_KANRI_NM = 32			' 管理区分名称
Const W_COL_MAX = 33				' 配列サイズ指定用
'(社員単位の情報)
Dim agWorkTb_S()			'社員毎のワーク編集用配列(0:基本～5:SP3)	
'(店舗単位の情報)
Dim agTankaSet(5,3)			'1:単価設定,0:未設定[0:基本～5:SP3,0:単価時間1～3:単価時間4]
Dim agTimeKbn(5,3)			'単価設定区分
Dim agTimeUp(5,3)			'単価Up率・額
Dim agTimeDate(5,1)			'単価対象日付[0:基本～5:SP3,0:From,1:To]
Dim agKihonKbn(5)			'基本単価設定区分
Dim agKihonUp(5)			'基本単価Up率・額

'プログレスバー
Dim agProgcnt
Dim agProgval
'ins-end Rev 5.4.8
'2009/01/14 add start by kita
Dim agintOuenHyoji          '応援表示有無     
Dim xOuenDate()             '日付ﾃﾞｰﾀ格納配列 
Const DATE_FROM = 0
Const DATE_TO = 1
Const KIHON = 0
Const SP1 = 1
Const SP2 = 2
Const SP3 = 3               
'2009/01/14 add end  by kita

	call Main


Sub Main()
'************************************************************************
'*  関数名　　: Sub asMain() 
'*  版数　　　: 001
'*  機能概要　: メイン処理
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/01/17 Ver 001 版数を001とする  by 大谷
'*  更新履歴　: 2009/03/03 Rev 9.1.13 応援入力支援機能追加     by 北原 
'*            : 2009/11/11 Rev 9.11.11 月度指定で締済の場合、集計ファイルより単価を取得 by M.Iiduka
'*            : 2010/2/24 Ver 10.2.24 帳票SVF対応、SVR対応 By 大庭
'************************************************************************
	Dim xIdx
	Dim xFlg		'データ有無
	Dim xShimebiFlg '勤怠マスタ登録有無

	'セッションチェック
	if not cfSessionChk then exit sub

	agstrSessionID	 = Request("hidSessionId")	'ｾｯｼｮﾝID
	agstrUserID		 = Request("hidUserId")		'ﾕｰｻﾞｰID
	agintHizukePhase = Request("hidHizukePhase") '抽出期間（0:月度指定 1:日付範囲指定）

	' 画面識別ID
	agintScreenId = Request("hidScreenId")
	If IsNull(agintScreenId) Or agintScreenId = "" Then
		agintScreenId = 0
	End If

	' 企業CD
	'If InStr(Request("selKigyoList"), "NOSELECT") > 0 Or Request("selKigyoList") = "" Then
	If InStr(Request("selKigyoList"), "-99") > 0 Or Request("selKigyoList") = "" Then
		' 選択無しが含まれている場合
		agintKigyoCd = "0"
	Else
		'If CLng(agintScreenId) = 2 And Request("selKigyoList") = 0 Then
		'	' FCザー企業画面からで企業CDが0の場合は自企業
		'	agintKigyoCd = Session("wk_ComCd")
		'Else
			agintKigyoCd = Request("selKigyoList")
		'End If
	End If
	' 店舗区分
	agintTenpoKbn	= Request("hidTenpoKbn")
	' 対象年月度／日付範囲
	if agintHizukePhase = 0 then
		'月度指定時
		agstrNengetu	= Request("Taisho_Year") & "/" & Request("Taisho_Month")
	else
		'日付範囲指定時
		agstrNengetu = Request("selHizuke_StartY") & "/" & right("0"& Request("selHizuke_StartM"),2)
		agstrHizuke_Start = agstrNengetu & "/" & right("0"& Request("selHizuke_StartD"),2)
		agstrHizuke_End = Request("selHizuke_EndY")&"/"& right("0"& Request("selHizuke_EndM"),2) & "/" & right("0"& Request("selHizuke_EndD"),2)
	end if
	
	' 従業員区分
	agintJugyoinKbn	= Request("rdoJugyoin")
	' ｿｰﾄ順
	agintSort = request("selSort")
	' 現在日時
	agstrDateTime   = Format(now,"yyyy/mm/dd") & " " & Format(now,"hh:nn:ss")

	if (cint(agintTenpoKbn) = 1) then
		'本部ﾛｸﾞｲﾝの場合
		agstrSelTenpo	= Request("selTenpo")	'選択店舗CD 

		If InStr(agstrSelTenpo, "NOSELECT") > 0 Or Trim(agstrSelTenpo) = "" Then
			' 選択された店舗に「選択無し」が含まれている場合
			agstrSelTenpo = "0"
		End If
	else
		'店舗
		agstrSelTenpo	= Request("hidTenpoCd")	'店舗CD
	end if

	' 部署CD
	If InStr(Request("selBusyo"), "NOSELECT") > 0 Or Trim(Request("selBusyo")) = "" Then
		agintBusyoCd = "0"
	Else
		agintBusyoCd = Request("selBusyo")
	End If
	' 管理区分CD
	If InStr(Request("selKanriKubun"), "NOSELECT") > 0 Or Trim(Request("selKanriKubun")) = "" Then
		agintKanriKubunCd = "0"
	Else
		agintKanriKubunCd = Request("selKanriKubun")
	End If
	' 表示所属
	agintHyoujiSyozoku = Request("rdoHyoujiSyozoku")
	
	'2009/01/14 add start by kita
	'応援表示
	agintOuenHyoji = Request("hidOuen")
	'2009/01/14 add end   by kita

	call csSetPGSTATUS_H()
	apcntStatus = 20
	call csSetPGSTATUS_Bar(1)
	
	'①データベース接続
	call cfConnectDatabase

	' 操作監視履歴に開始を記録
	If PG_KANSHI = "ON" Then
		Call cfSrchWriteLog(False, agstrDateTime)
	End If

	If agintKigyoCd = 0 Then
		' 企業選択が「選択無し」の場合は対象となる企業,店舗を取得
		If afGetTaisyoKigyo= False Then Exit Sub

		xFlg = False
		xShimebiFlg = false
		' 取得した企業CD配列から1企業ずつ処理実行
		For Each agintKigyoCd In agstrKigyoArray
			' 締日取得
			select case afGetShimebi 
			case SQL_NG '異常終了
				call asMsgHTML("処理がタイムアウトになりました","時間をおいて再度実行してください") 
				exit sub
			case SQL_DATA_NONE 'ﾃﾞｰﾀ無し…次の企業へ
			case SQL_SUCCESS   '成功

				xShimebiFlg = true
				
''				' 該当企業の処理対象店舗を取得
''				If afGetTaisyoTenpo = False Then Exit Sub

				'ワーク作成
				select case afoutWork1
					case SQL_NG
						call asMsgHTML("処理がタイムアウトになりました","時間をおいて再度実行してください")
						exit sub
					Case SQL_SUCCESS
						' 1企業でも見つかればOK
						xFlg = True
						
						
						'ワークの残りの項目をUPDATE
						if afWorkUpdate = false then
							call asMsgHTML("処理がタイムアウトになりました","時間をおいて再度実行してください")
							exit sub
						end if	
				end select
					
			end select
			
		Next
		
		'全対象企業にて勤怠企業マスタに登録無し
		if xShimebiFlg = false then
			If PG_KANSHI = "ON" Then
				' 操作監視履歴意終了を出力
				Call cfSrchWriteEndLog(false, agstrDateTime)
			End If

			call asMsgHTML("勤怠基本マスタが設定されていません","")
			exit sub
		end if
		
		'全対象企業にてデータが見つからなかった
		If xFlg = False Then
			If PG_KANSHI = "ON" Then
				' 操作監視履歴意終了を出力
				Call cfSrchWriteEndLog(false, agstrDateTime)
			End If

			Call asMsgHTML("検索データはありませんでした","")
			Exit Sub
		End If
	Else
		'締日取得
		select case afGetShimebi 
		case SQL_NG        '異常終了
			call asMsgHTML("処理がタイムアウトになりました","時間をおいて再度実行してください") 
			exit sub
		case SQL_DATA_NONE 'ﾃﾞｰﾀ無し…次の企業へ
			call asMsgHTML("勤怠基本マスタが設定されていません","")
			exit sub
		end select

		'ワーク作成
		select case afoutWork1
		case SQL_NG
			call asMsgHTML("処理がタイムアウトになりました","時間をおいて再度実行してください")
			exit sub
		case SQL_DATA_NONE
			If PG_KANSHI = "ON" Then
				' 操作監視履歴意終了を出力
				Call cfSrchWriteEndLog(false, agstrDateTime)
			End If

			call asMsgHTML("検索データはありませんでした","")
			exit sub
		end select
		
		'ワークの残りの項目をUPDATE
		if afWorkUpdate = false then
			call asMsgHTML("処理がタイムアウトになりました","時間をおいて再度実行してください")
			exit sub
		end if			
	End If
	


	'Call afOpenRpt
	'帳票出力
	call afReportHTML
	
end sub
%>

<%
Function afGetTaisyoKigyo()
'************************************************************************
'*  関数名　　: Function afGetTaisyoKigyo
'*  版数　　　: 001
'*  機能概要　: 処理対象の企業CDを取得
'*  引数　　　: 無し
'*  戻り値　　: True:正常 False:異常
'*  備考　　　:
'*  更新履歴　: 2006/05/30 Rev 6.5.30 新規作成 by 安倍
'*            : 2009/06/11 Ver 9.6.11 企業選択なしのとき、店舗･部署･管理区分を全件表示するよう修正 By 大庭
'************************************************************************
	Dim xSql
	Dim xCnt
	Dim xTenpo
	Dim xIdx

	afGetTaisyoKigyo = False

	select case CInt(agintScreenId)
	case 1
		' ﾛｸﾞｲﾝ企業がFCジー企業
		xSql = "select 企業CD from M_店舗 where "
		xSql = xSql & " FCｵｰﾅｰ企業CD = " & Session("wk_ComCd") & " "

	case 2
		' ﾛｸﾞｲﾝ企業がFCｻﾞｰ企業
		xSql = "select 企業CD from M_店舗 where "
		xSql = xSql & " (FCｻﾞｰ企業CD = " & Session("wk_ComCd") & " or 企業CD = " & Session("wk_ComCd") & ") "
	
		
	case 3
		'SVR
		' ﾛｸﾞｲﾝ企業がFCｻﾞｰ企業
		xSql = "select 企業CD from M_SVR担当店舗 where "
		xSql = xSql & " (ﾛｸﾞｲﾝ企業CD = " & Session("wk_ComCd") & " or ﾛｸﾞｲﾝﾕｰｻﾞID = '" & Session("LOGONID") & "') "
		
	End select
		
	'店舗が選択されてるとき
	if agstrSelTenpo <> "0" then
		xTenpo = split(agstrSelTenpo,",")
		xSql = xSql & " and right('0000000' + convert(varchar,企業CD),8)"
		xSql = xSql & "   + right('000' + convert(varchar,店舗CD),4) in ("	
		for xIdx = 0 to ubound(xTenpo)
			if xIdx <> ubound(xTenpo) then
				xSql = xSql & "'" & trim(xTenpo(xIdx)) & "',"
			else
				xSql = xSql & "'" & trim(xTenpo(xIdx)) & "')"
			end if 
		next		
	end if	
	
	xSql = xSql & " group by 企業CD order by 企業CD "

	Select Case cfMkArraySearchData(xSql, xCnt, agstrKigyoArray, False)
		Case SQL_NG
			Call asMsgHTML("処理がタイムアウトになりました","時間をおいて再度実行してください")
			call csOutputLogTxt(err.number, "afGetTaisyoKigyo(crw.asp):" & err.Description & "【SQL】" & xSql, "Error","gbr040")
			Exit Function
		Case SQL_DATA_NONE
			Call asMsgHTML("処理対象の企業がありません","")
			Exit Function
	End Select

	afGetTaisyoKigyo = True
	Exit Function
End Function
%>

<%
''Function afGetTaisyoTenpo()
'''************************************************************************
'''*  関数名　　: Function afGetTaisyoTenpo
'''*  版数　　　: 001
'''*  機能概要　: 処理対象の店舗CDを取得
'''*  引数　　　: 無し
'''*  戻り値　　: True:正常 False:異常
'''*  備考　　　:
'''*  更新履歴　: 2006/05/30 Rev 6.5.30 新規作成 by 安倍
'*              : 2009/06/11 Ver 9.6.11 コメントアウト By 大庭
'''************************************************************************
''	Dim xSql
''	Dim xCnt
''	Dim xTemp()
''	Dim xIdx
''
''	afGetTaisyoTenpo = False
''
''	xSql = "select 店舗CD from M_店舗 where "
''	If CInt(agintScreenId) = 1 Then
''		' ﾛｸﾞｲﾝ企業がFCｼﾞｰ企業
''		xSql = xSql & " FCｵｰﾅｰ企業CD = " & Session("wk_ComCd")
''		xSql = xSql & " and 企業CD = " & agintKigyoCd
''	Else
''		If CStr(Trim(Session("wk_ComCd"))) <> CStr(Trim(agintKigyoCd)) Then
''			xSql = xSql & " (FCｻﾞｰ企業CD = " & Session("wk_ComCd") & " and 企業CD = " & agintKigyoCd & ") "
''		Else
''			xSql = xSql & " 企業CD = " & agintKigyoCd
''		End If 
''	End If
''	xSql = xSql & " group by 店舗CD order by 店舗CD "
''
''	Select Case cfMkArraySearchData(xSql, xCnt, xTemp, False)
''		Case SQL_NG
''			Call asMsgHTML("処理がタイムアウトになりました","時間をおいて再度実行してください")
''			call csOutputLogTxt(err.number, "afGetTaisyoTenpo(crw.asp):" & err.Description & "【SQL】" & xSql, "Error","gbr040")
''			Exit Function
''		Case SQL_DATA_NONE
''			Call asMsgHTML("処理対象の店舗がありません","")
''			Exit Function
''	End Select
''
''	agstrSelTenpo = ""
''	For xIdx = 0 To UBound(xTemp, 2)
''		If CStr(agstrSelTenpo) <> "" Then
''			agstrSelTenpo = agstrSelTenpo & ","
''		End If
''		agstrSelTenpo = agstrSelTenpo & xTemp(0, xIdx)
''	Next
''	afGetTaisyoTenpo = True
''	Exit Function
''End Function
%>

<%
function afExe(pSql,pCnt)
'************************************************************************
'*  関数名　　: sub afExe() 
'*  版数　　　: 001
'*  機能概要　: SQL実行
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2003/10/09 Ver 001 版数を001とする  by 山村
'************************************************************************

	on error resume next

	'データベース接続
	call cfConnectDatabase
	objConn.CommandTimeout = SQL_TIMEOUT
	objConn.execute pSql,pCnt
	
	if err<>0 then
		call asMsgHTML("処理がタイムアウトになりました","時間をおいて再度実行してください")
		afExe = false
	else
		afExe =true
	end if
		
	'データベース接続解除
	call cfCloseDatabase

end function
%>

<%
''sub afOpenRpt()
'''************************************************************************
'''*  関数名　　: sub afOpenRpt() 
'''*  版数　　　: 001
'''*  機能概要　: レポート表示
'''*  引数　　　: 無し
'''*  戻り値　　: 無し
'''*  備考　　　:
'''*  更新履歴　: 2001/02/09 Ver 001 版数を001とする  by 大谷
'''*  更新履歴　: 2009/01/20 Rev 9.1.13 応援入力支援機能追加     by 北原
'''*  更新履歴　: 2009/11/11 Rev 9.11.11 月度指定で締済の場合、集計ファイルより単価を取得 by M.Iiduka
'''************************************************************************
''
''on error resume next
''
''	'ワーク抽出ＳＱＬ
''	agstrSQL = "SELECT WB_勤怠集計表_従業員2.SESSIONID,WB_勤怠集計表_従業員2.作成日時,WB_勤怠集計表_従業員2.企業CD"
''	agstrSQL = agstrSQL & ",WB_勤怠集計表_従業員2.企業名称,WB_勤怠集計表_従業員2.店舗CD,WB_勤怠集計表_従業員2.店舗名称"
''	agstrSQL = agstrSQL & ",WB_勤怠集計表_従業員2.部署CD,WB_勤怠集計表_従業員2.部署名称,WB_勤怠集計表_従業員2.月度,WB_勤怠集計表_従業員2.社員CD,WB_勤怠集計表_従業員2.氏名"
''	agstrSQL = agstrSQL & ",WB_勤怠集計表_従業員2.社員区分,WB_勤怠集計表_従業員2.社員区分名,WB_勤怠集計表_従業員2.管理区分,WB_勤怠集計表_従業員2.管理区分名称"
''	agstrSQL = agstrSQL & ",WB_勤怠集計表_従業員2.適用区分,WB_勤怠集計表_従業員2.適用区分名,WB_勤怠集計表_従業員2.[出力行№]"
''	agstrSQL = agstrSQL & ",WB_勤怠集計表_従業員2.実労働時間,WB_勤怠集計表_従業員2.単価1時間,WB_勤怠集計表_従業員2.単価2時間"
''	agstrSQL = agstrSQL & ",WB_勤怠集計表_従業員2.単価3時間,WB_勤怠集計表_従業員2.単価4時間"
''	'締めが終わっていれば集計ﾌｧｲﾙに持つ単価をもってくる(FROM日付判断)
''	agstrSQL = agstrSQL & ",CASE WHEN WB_勤怠集計表_従業員2.社員区分 = 0 THEN "
''	agstrSQL = agstrSQL & "(CASE WHEN B_勤怠締集計社員F.企業CD IS NULL THEN WB_勤怠集計表_従業員2.単価1 ELSE "
''	agstrSQL = agstrSQL & " (CASE WHEN B_勤怠締集計社員F.新単価開始日<='" & agstrDateF & "' THEN B_勤怠締集計社員F.新単価1 ELSE B_勤怠締集計社員F.単価1 END) END) ELSE"
''	agstrSQL = agstrSQL & "(CASE WHEN B_勤怠締集計PAF.企業CD IS NULL THEN WB_勤怠集計表_従業員2.単価1 ELSE "
''	agstrSQL = agstrSQL & " (CASE WHEN B_勤怠締集計PAF.新単価開始日<='" & agstrDateFPA & "' THEN B_勤怠締集計PAF.新単価1 ELSE B_勤怠締集計PAF.単価1 END) END) END 単価1"
''	agstrSQL = agstrSQL & ",CASE WHEN WB_勤怠集計表_従業員2.社員区分 = 0 THEN "
''	agstrSQL = agstrSQL & "(CASE WHEN B_勤怠締集計社員F.企業CD IS NULL THEN WB_勤怠集計表_従業員2.単価2 ELSE "
''	agstrSQL = agstrSQL & " (CASE WHEN B_勤怠締集計社員F.新単価開始日<='" & agstrDateF & "' THEN B_勤怠締集計社員F.新単価2 ELSE B_勤怠締集計社員F.単価2 END) END) ELSE"
''	agstrSQL = agstrSQL & "(CASE WHEN B_勤怠締集計PAF.企業CD IS NULL THEN WB_勤怠集計表_従業員2.単価2 ELSE "
''	agstrSQL = agstrSQL & " (CASE WHEN B_勤怠締集計PAF.新単価開始日<='" & agstrDateFPA & "' THEN B_勤怠締集計PAF.新単価2 ELSE B_勤怠締集計PAF.単価2 END) END) END 単価2"
''	agstrSQL = agstrSQL & ",CASE WHEN WB_勤怠集計表_従業員2.社員区分 = 0 THEN "
''	agstrSQL = agstrSQL & "(CASE WHEN B_勤怠締集計社員F.企業CD IS NULL THEN WB_勤怠集計表_従業員2.単価3 ELSE "
''	agstrSQL = agstrSQL & " (CASE WHEN B_勤怠締集計社員F.新単価開始日<='" & agstrDateF & "' THEN B_勤怠締集計社員F.新単価3 ELSE B_勤怠締集計社員F.単価3 END) END) ELSE"
''	agstrSQL = agstrSQL & "(CASE WHEN B_勤怠締集計PAF.企業CD IS NULL THEN WB_勤怠集計表_従業員2.単価3 ELSE "
''	agstrSQL = agstrSQL & " (CASE WHEN B_勤怠締集計PAF.新単価開始日<='" & agstrDateFPA & "' THEN B_勤怠締集計PAF.新単価3 ELSE B_勤怠締集計PAF.単価3 END) END) END 単価3"
''	agstrSQL = agstrSQL & ",CASE WHEN WB_勤怠集計表_従業員2.社員区分 = 0 THEN "
''	agstrSQL = agstrSQL & "(CASE WHEN B_勤怠締集計社員F.企業CD IS NULL THEN WB_勤怠集計表_従業員2.単価4 ELSE "
''	agstrSQL = agstrSQL & " (CASE WHEN B_勤怠締集計社員F.新単価開始日<='" & agstrDateF & "' THEN B_勤怠締集計社員F.新単価4 ELSE B_勤怠締集計社員F.単価4 END) END) ELSE"
''	agstrSQL = agstrSQL & "(CASE WHEN B_勤怠締集計PAF.企業CD IS NULL THEN WB_勤怠集計表_従業員2.単価4 ELSE "
''	agstrSQL = agstrSQL & " (CASE WHEN B_勤怠締集計PAF.新単価開始日<='" & agstrDateFPA & "' THEN B_勤怠締集計PAF.新単価4 ELSE B_勤怠締集計PAF.単価4 END) END) END 単価4"
''
''	agstrSQL = agstrSQL & ",WB_勤怠集計表_従業員2.早出時間,WB_勤怠集計表_従業員2.残業時間,WB_勤怠集計表_従業員2.深夜時間,WB_勤怠集計表_従業員2.深夜残業時間"
''	agstrSQL = agstrSQL & ",WB_勤怠集計表_従業員2.出勤日数,WB_勤怠集計表_従業員2.有休日数,WB_勤怠集計表_従業員2.欠勤日数"
''	agstrSQL = agstrSQL & ",WB_勤怠集計表_従業員2.人件費,WB_勤怠集計表_従業員2.人件費累計,WB_勤怠集計表_従業員2.ﾛｸﾞｲﾝ企業CD,WB_勤怠集計表_従業員2.ﾛｸﾞｲﾝ企業名称"
''	agstrSQL = agstrSQL & ",WB_勤怠集計表_従業員2.応援区分,WB_勤怠集計表_従業員2.実労働時間応援,WB_勤怠集計表_従業員2.単価1時間応援,WB_勤怠集計表_従業員2.単価2時間応援"
''	agstrSQL = agstrSQL & ",WB_勤怠集計表_従業員2.単価3時間応援,WB_勤怠集計表_従業員2.単価4時間応援,WB_勤怠集計表_従業員2.出勤日数応援,WB_勤怠集計表_従業員2.人件費応援"
''	agstrSQL = agstrSQL & ",WB_勤怠集計表_従業員2.人件費累計応援,WB_勤怠集計表_従業員2.所属店舗CD,WB_勤怠集計表_従業員2.所属店舗名称"
''	agstrSQL = agstrSQL & ", " & agintScreenId & " as 画面ID, " & agintSort & " as ｿｰﾄ順 "
''	'2009/01/20 add start by kita
''	agstrSQL = agstrSQL & ",case when WB_勤怠集計表_従業員2.応援区分 < 2 then 0 else 1 end as 応援出力区分 "
''	agstrSQL = agstrSQL & "," & trim(agintOuenHyoji) & " as 応援表示有無 "
''	agstrSQL = agstrSQL & ",case when 応援出ﾃﾞｰﾀ有無.社員CD is null then 0 else 1 end as 応援出ﾃﾞｰﾀ有無 "
''	'2009/01/20 add end   by kita
''	If CInt(agintSort) < 2 Then
''		' 店舗が改頁条件
''		agstrSQL = agstrSQL & ", right('0000' + convert(varchar, WB_勤怠集計表_従業員2.店舗CD), 4) "
''	Else
''		If CInt(agintSort) > 3 Then
''			' 管理区分が改頁条件
''			agstrSQL = agstrSQL & ", right('0000' + convert(varchar, WB_勤怠集計表_従業員2.店舗CD), 4) + right('0000' + convert(varchar, WB_勤怠集計表_従業員2.部署CD), 4) + right('00' + convert(varchar, WB_勤怠集計表_従業員2.管理区分), 2) "
''		Else
''			' 部署が改頁条件"
''			agstrSQL = agstrSQL & ", right('0000' + convert(varchar, WB_勤怠集計表_従業員2.店舗CD), 4) + right('0000' + convert(varchar, WB_勤怠集計表_従業員2.部署CD), 4) "
''		End If
''	End If
''	agstrSQL = agstrSQL & " as 改頁項目 FROM WB_勤怠集計表_従業員2 "
''	'2009/01/20 add start by kita
''	agstrSQL = agstrSQL & " left join WB_勤怠集計表_従業員2 応援出ﾃﾞｰﾀ有無 on "
''	agstrSQL = agstrSQL & " WB_勤怠集計表_従業員2.SESSIONID=応援出ﾃﾞｰﾀ有無.SESSIONID and "
''	agstrSQL = agstrSQL & " WB_勤怠集計表_従業員2.作成日時=応援出ﾃﾞｰﾀ有無.作成日時 and "
''	agstrSQL = agstrSQL & " WB_勤怠集計表_従業員2.企業CD=応援出ﾃﾞｰﾀ有無.企業CD and "
''	agstrSQL = agstrSQL & " WB_勤怠集計表_従業員2.店舗CD=応援出ﾃﾞｰﾀ有無.店舗CD and "
''	agstrSQL = agstrSQL & " WB_勤怠集計表_従業員2.部署CD=応援出ﾃﾞｰﾀ有無.部署CD and "
''	agstrSQL = agstrSQL & " WB_勤怠集計表_従業員2.社員CD=応援出ﾃﾞｰﾀ有無.社員CD and "
''	agstrSQL = agstrSQL & " 応援出ﾃﾞｰﾀ有無.適用区分=6 and "
''	agstrSQL = agstrSQL & " 応援出ﾃﾞｰﾀ有無.応援区分=1 "
''	'2009/01/20 add end   by kita
''	
''	agstrSQL = agstrSQL & "LEFT JOIN (SELECT * FROM B_勤怠締集計F "
''	agstrSQL = agstrSQL & "WHERE 年月='" & agstrNengetuS & "') B_勤怠締集計社員F ON "
''	agstrSQL = agstrSQL & " WB_勤怠集計表_従業員2.企業CD = B_勤怠締集計社員F.企業CD AND"
''	agstrSQL = agstrSQL & " WB_勤怠集計表_従業員2.社員CD = B_勤怠締集計社員F.社員CD AND"
''	agstrSQL = agstrSQL & " WB_勤怠集計表_従業員2.適用区分 = B_勤怠締集計社員F.適用区分 "
''	agstrSQL = agstrSQL & "LEFT JOIN (SELECT * FROM B_勤怠締集計F "
''	agstrSQL = agstrSQL & "WHERE 年月='" & agstrNengetuPA & "') B_勤怠締集計PAF ON "
''	agstrSQL = agstrSQL & " WB_勤怠集計表_従業員2.企業CD = B_勤怠締集計PAF.企業CD AND"
''	agstrSQL = agstrSQL & " WB_勤怠集計表_従業員2.社員CD = B_勤怠締集計PAF.社員CD AND"
''	agstrSQL = agstrSQL & " WB_勤怠集計表_従業員2.適用区分 = B_勤怠締集計PAF.適用区分 "
''	
''	agstrSQL = agstrSQL & "WHERE WB_勤怠集計表_従業員2.SESSIONID = '" & agstrSessionID & "'"
''	agstrSQL = agstrSQL & " AND WB_勤怠集計表_従業員2.作成日時 = '" & agstrDateTime & "'"
''
''	'agstrSQL = agstrSQL & " order by WB_勤怠集計表_従業員2.企業CD, WB_勤怠集計表_従業員2.店舗CD, 応援出力区分 "
''	agstrSQL = agstrSQL & " order by case when WB_勤怠集計表_従業員2.企業CD=" & SESSION("Wk_ComCD") & " then 0 else WB_勤怠集計表_従業員2.企業CD end"
''	agstrSQL = agstrSQL & " , WB_勤怠集計表_従業員2.店舗CD, 応援出力区分 "
''	Select Case agintSort
''		Case 0	'店舗(改頁), 従業員区分
''			agstrSQL = agstrSQL & " , WB_勤怠集計表_従業員2.社員区分, WB_勤怠集計表_従業員2.社員CD "
''		Case 1	'店舗(改頁), 従業員コード
''			agstrSQL = agstrSQL & " , WB_勤怠集計表_従業員2.社員CD "
''		Case 2	'店舗, 部署(改頁), 従業員区分
''			agstrSQL = agstrSQL & " , WB_勤怠集計表_従業員2.部署CD, WB_勤怠集計表_従業員2.社員区分, WB_勤怠集計表_従業員2.社員CD "
''		Case 3	'店舗, 部署(改頁), 従業員コード
''			agstrSQL = agstrSQL & " , WB_勤怠集計表_従業員2.部署CD, WB_勤怠集計表_従業員2.社員CD "
''		Case 4	'店舗, 部署, 管理区分(改頁), 従業員区分
''			agstrSQL = agstrSQL & " , WB_勤怠集計表_従業員2.部署CD, WB_勤怠集計表_従業員2.管理区分, WB_勤怠集計表_従業員2.社員区分, WB_勤怠集計表_従業員2.社員CD "
''		Case 5	'店舗, 部署, 管理区分(改頁), 従業員コード
''			agstrSQL = agstrSQL & " , WB_勤怠集計表_従業員2.部署CD, WB_勤怠集計表_従業員2.管理区分, WB_勤怠集計表_従業員2.社員CD "
''	End Select
''
'''' Response.Write agstrSQL
'''' Response.End
''	call csSetPGSTATUS_Bar(1)
''	
''	'ｱｸﾃｨﾌﾞﾚﾎﾟｰﾄ作成
''	Set rptServer = server.CreateObject(AR2_COMMON & ".RptServer")
''
''	'デバッグ用のログを出力します。
''	rptServer.Debugging = false
''	rptServer.RPXName = ("gbr040.rpx")
''	rptServer.SQL=agstrSQL
''	rptServer.CommandTime = RPT_TIMEOUT
''	rptServer.ConnectString = DB_CONNECTSTRING_ARPT
''	rptServer.RptPath = RPT_OUTPUT_PATH
''	rptServer.RpxPath = RPX_PATH
''	'ﾊﾟﾗﾒｰﾀ指定(ﾍﾟｰｼﾞ・日付・時間・指定日・日付指定・出力区分)
''	rptServer.PagePtn = Request("hidPage")
''	rptServer.DatePtn = Request("hidDate")
''	rptServer.TimePtn = Request("hidTime")
''	'WebサーバーにRDFファイルを保存し、ファイル名を取得します。
''	fname = rptServer.SaveToRDFFile()
''
''	call csSetPGSTATUS_F()
''	call csClsPGSTATUS()

%>
<script language="javascript">
<!--//２重クリック防止
	//CommandRedrawOK();
//-->
</script>
<%
				
''	If fname<> "" Then ' 成功
''		'操作監視履歴(検索終了)
''		if PG_KANSHI="ON" then
''			call cfSrchWriteEndLog(False, agstrDateTime)
''		end if
''		call cfCloseDatabase
''			
''		'ActiveX Controlのコードを作成します。
''		Call SendActiveXHTML2(false,"parent.fraCommand.afPreview();")
''			
''	Else '<!-- rptServer.RunReport() 失敗 -->
''			
''		Call SendRunReportError()
''	End If
''			
''	Set rptServer = Nothing
''
''	Call CloseAndCleanup()
''
''    'データベース接続解除
''	call cfCloseDatabase
''end sub

%>


<%
Function afReportHTML()
'************************************************************************
'*  関数名　　: Function afReportHTML() 
'*  版数　　　: 001
'*  機能概要　: 帳票表示HTMLの作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2010/02/08 Ver 10.2.8　SVF化対応 by 大庭
'************************************************************************
	Dim xSql
	Dim xCnt
	Dim xobjSvf		'帳票エンジン
	Dim xIdx

On Error Resume Next
	
	afReportHTML = False

'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_Bar(1)
'☆☆☆　Satus表示　☆☆☆☆

	'帳票データ抽出用SQL
	xSql = "SELECT SVB_勤怠集計表_従業員.* , " & agintScreenId & " as 画面ID, " & agintSort & " as ｿｰﾄ順 "
	xSql = xSql & ",case when SVB_勤怠集計表_従業員.応援区分 < 2 then 0 else 1 end as 応援出力区分 "
	xSql = xSql & "," & trim(agintOuenHyoji) & " as 応援表示有無 "
	xSql = xSql & ",right('0000000'+convert(varchar,SVB_勤怠集計表_従業員.企業CD),8)+"
	If CInt(agintSort) < 2 Then
		' 店舗が改頁条件
		xSql = xSql & " right('0000'+convert(varchar,SVB_勤怠集計表_従業員.店舗CD),4) "
	Else
		If CInt(agintSort) > 3 Then
			' 管理区分が改頁条件
			xSql = xSql & " right('0000'+convert(varchar,SVB_勤怠集計表_従業員.店舗CD),4)+right('0000'+convert(varchar,SVB_勤怠集計表_従業員.部署CD),4)+right('00'+convert(varchar,SVB_勤怠集計表_従業員.管理区分),2) "
		Else
			' 部署が改頁条件"
			xSql = xSql & " right('0000'+convert(varchar,SVB_勤怠集計表_従業員.店舗CD),4)+right('0000'+convert(varchar,SVB_勤怠集計表_従業員.部署CD),4) "
		End If
	End If
	xSql = xSql & " as 改ページキー "
	xSql = xSql & " ,right('       '+convert(varchar,SVB_勤怠集計表_従業員.社員CD),8) as 社員CD表示"
	xSql = xSql & " FROM SVB_勤怠集計表_従業員 "

	xSql = xSql & "WHERE SVB_勤怠集計表_従業員.SESSIONID = '" & agstrSessionID & "'"
	xSql = xSql & " AND SVB_勤怠集計表_従業員.作成日時 = '" & agstrDateTime & "'"

	'xSql = xSql & " order by SVB_勤怠集計表_従業員.企業CD, SVB_勤怠集計表_従業員.店舗CD, 応援出力区分 "
	xSql = xSql & " order by case when SVB_勤怠集計表_従業員.企業CD=" & SESSION("Wk_ComCD") & " then 0 else SVB_勤怠集計表_従業員.企業CD end"
	xSql = xSql & " , SVB_勤怠集計表_従業員.店舗CD, 応援出力区分 "
	Select Case agintSort
		Case 0	'店舗(改頁), 従業員区分
			xSql = xSql & " , SVB_勤怠集計表_従業員.社員区分, SVB_勤怠集計表_従業員.社員CD "
		Case 1	'店舗(改頁), 従業員コード
			xSql = xSql & " , SVB_勤怠集計表_従業員.社員CD "
		Case 2	'店舗, 部署(改頁), 従業員区分
			xSql = xSql & " , SVB_勤怠集計表_従業員.部署CD, SVB_勤怠集計表_従業員.社員区分, SVB_勤怠集計表_従業員.社員CD "
		Case 3	'店舗, 部署(改頁), 従業員コード
			xSql = xSql & " , SVB_勤怠集計表_従業員.部署CD, SVB_勤怠集計表_従業員.社員CD "
		Case 4	'店舗, 部署, 管理区分(改頁), 従業員区分
			xSql = xSql & " , SVB_勤怠集計表_従業員.部署CD, SVB_勤怠集計表_従業員.管理区分, SVB_勤怠集計表_従業員.社員区分, SVB_勤怠集計表_従業員.社員CD "
		Case 5	'店舗, 部署, 管理区分(改頁), 従業員コード
			xSql = xSql & " , SVB_勤怠集計表_従業員.部署CD, SVB_勤怠集計表_従業員.管理区分, SVB_勤怠集計表_従業員.社員CD "
	End Select	
	
	'帳票データの存在チェック
	Select Case csIsReportDataExist(xSql, false)
		Case SQL_NG
			'SQLエラー
			call asMsgHTML("処理がタイムアウトになりました","時間をおいて再度実行してください")
			Exit Function
		Case SQL_DATA_NONE
			'データ無し
			call asMsgHTML("検索データはありませんでした","")
			Exit Function
	End Select
	
'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_Bar(1)
'☆☆☆　Satus表示　☆☆☆☆	
	
	'帳票エンジンのオブジェクト生成
	Set xobjSvf = New SvfAccessor
	
	'レイアウトファイル名
	xobjSvf.pLayoutFileName = "gbr040.xml"
	'データ抽出SQL
	xobjSvf.pSql = xSql
	'出力形式(ページ,日付,時間)
	xobjSvf.SetFormat Request("hidPage"), Request("hidDate"), Request("hidTime")

	if agintHizukePhase = 0 then
		xobjSvf.AddItemAssign "範囲名","月度　 ："
	else
		xobjSvf.AddItemAssign "範囲名","年月日 ："
	end if
	
	'帳票出力処理実行
	fName = xobjSvf.Execute()
	bRunSuccess = (fName <> "")
	iWhichRpt = CInt(Request.QueryString("cboReport"))
	
	'オブジェクトの破棄
	Set xobjSvf = Nothing


	'操作監視履歴(検索終了)
	if PG_KANSHI="ON" then
		call cfSrchWriteEndLog(False, agstrDateTime)
	end if
	
'☆☆☆　Satus表示　☆☆☆☆
	Call csSetPGSTATUS_F()
	Call csClsPGSTATUS()
'☆☆☆　Satus表示　☆☆☆☆

%>
<script language="javascript">
<!--
	CommandRedrawOK();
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
	
	afReportHTML = True

End Function
%>


<%
function afGetShimebi()
'************************************************************************
'*  関数名　　: function afGetShimebi() 
'*  版数　　　: 001
'*  機能概要　: 締め日取得
'*  引数　　　: 
'*  戻り値　　: SQL_DATA_NONE ﾃﾞｰﾀ無し,SQL_NG 異常終了 SQL_SUCCESS 成功
'*  備考　　　: 日付範囲指定時はセレクトボックスにて選択した日付を使用
'*  更新履歴　: 2001/01/17 Ver 001 版数を001とする  by 大谷
'*  　　　　　: 2001/09/03 勤怠基本ﾏｽﾀから金額計算端数を抽出(人権費用)
'*          　: 2001/10/31 Ver 002 版数を001とする  by 宮城  PA締日対応
'*            : 2006/05/30 Rev 6.5.30 「選択無し」による複数企業処理対応 by 安倍
'*          　: 2007/08/06 Rev 7.8.6 ｢日付範囲指定｣の機能追加 by 大庭
'*            : 2009/11/11 Rev 9.11.11 月度指定で締済の場合、集計ファイルより単価を取得 by M.Iiduka
'************************************************************************
Dim apstrSql
Dim apintRecCnt
	
	agstrSysDate = left(cfSetDatetime(),10) 'ｼｽﾃﾑ日付	
	
	'店舗マスタからデータ取得
	apstrSql = "SELECT 締日,月度ﾌﾗｸﾞ,金額計算端数,締日PA,月度ﾌﾗｸﾞPA "
	apstrSql = apstrSql & " FROM M_勤怠基本 "
	apstrSql = apstrSql & " WHERE 企業CD = " & agintKigyoCd
			 
	select case cfMkArraySearchData(apstrSql,apintRecCnt,agstrShimebi,False)
		case SQL_NG
			'エラー
			call csOutputLogTxt(err.number, "afGetShimebi(crw.asp):" & err.Description & "【SQL】" & agstrSql, "Error","gbr040")
			afGetShimebi = SQL_NG
			exit function
		case SQL_DATA_NONE
			'検索データ無し
			afGetShimebi = SQL_DATA_NONE
			exit function
		case SQL_SUCCESS
			if (agstrShimebi(0,0)="0") or isnull(agstrShimebi(0,0)) then
				afGetShimebi = SQL_DATA_NONE
				exit function
			end if
			afGetShimebi = SQL_SUCCESS
	end select

	'端数処理
	aglngHasu = agstrShimebi(2,0)
	
	'月度指定時
	if agintHizukePhase = 0 then 
		'社員の開始日・終了日取得
		call csGetGetudoDate(agstrNengetu,agstrShimebi(0,0),agstrShimebi(1,0),agstrDateF,agstrDateT)
		'PAの開始日・終了日取得 2001/10/31 宮城
		call csGetGetudoDate(agstrNengetu,agstrShimebi(3,0),agstrShimebi(4,0),agstrDateFPA,agstrDateTPA)
		
		agstrNengetuS=agstrNengetu
		agstrNengetuPA=agstrNengetu
	else
	'日付範囲指定時
		agstrDateF = agstrHizuke_Start   '社員の開始日
		agstrDateT = agstrHizuke_End     '社員の終了日
		agstrDateFPA = agstrHizuke_Start 'PAの開始日
		agstrDateTPA = agstrHizuke_End   'PAの終了日
		
		'FROM日付：社員の月度取得
		call csGetGetudo(agstrDateF,agstrShimebi(0,0),agstrShimebi(1,0),agstrNengetuS)	'月度取得
		'FROM日付：PAの開始日・終了日取得
		call csGetGetudo(agstrDateF,agstrShimebi(3,0),agstrShimebi(4,0),agstrNengetuPA)	'月度取得		
		
	end if
	
End function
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
'*  更新履歴　: 2000/12/01 Ver 001 版数を001とする  by 大谷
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

function afoutWork1()
'************************************************************************
'*  関数名　　: afoutWork1
'*  版数　　　: 001
'*  機能概要　: ワーク作成
'*  引数　　　: 無し
'*  戻り値　　: SQL_DATA_NONE･･･ﾃﾞｰﾀ無し,SQL_NG･･･ﾃﾞｰﾀﾍﾞｰｽｴﾗｰ,SQL_SUCCESS…成功
'*  備考　　　:
'*  更新履歴　: 2005/04/04 Ver 001 版数を001とする  by nishimura
'************************************************************************
	Dim xSql
	Dim xIdx
	Dim xIdx2
	Dim xCnt
	Dim xSimeYm			'勤怠締月度
	Dim xTenpo
	
	on error resume next
	
	afoutWork1 = SQL_NG
	
	'--------------------------------------------------------------------
	'①M_店舗から対象データを抽出し締日を取得
	'--------------------------------------------------------------------
	xSql = "SELECT "
	xSql = xSql & " M_企業.企業略称"
	xSql = xSql & ",M_店舗.店舗CD,M_店舗.店舗名称,M_店舗.業態CD"
	xSql = xSql & ",勤怠締企業CHK.締年月度 AS 企業締年月度"
	xSql = xSql & ",勤怠締企業CHK.締年月度PA AS 企業締年月度PA"
	xSql = xSql & ",勤怠締店舗CHK.締年月度 AS 店舗締年月度"
	xSql = xSql & ",勤怠締店舗CHK.締年月度PA AS 店舗締年月度PA "
	
	xSql = xSql & "FROM M_企業 "
	xSql = xSql & "LEFT JOIN M_店舗 ON"
	xSql = xSql & " M_店舗.企業CD = M_企業.企業CD "
	xSql = xSql & "LEFT JOIN ("
	xSql = xSql & " SELECT 企業CD, 店舗CD,締年月度,締年月度PA"
	xSql = xSql & " FROM B_勤怠締F"	
	xSql = xSql & " WHERE 店舗CD = 0 ) AS 勤怠締企業CHK"
	xSql = xSql & " ON M_企業.企業CD = 勤怠締企業CHK.企業CD "	
	xSql = xSql & "LEFT JOIN ("
	xSql = xSql & " SELECT 企業CD, 店舗CD,締年月度,締年月度PA"	
	xSql = xSql & " FROM B_勤怠締F"
	xSql = xSql & " WHERE 店舗CD > 0 ) AS 勤怠締店舗CHK"	
	xSql = xSql & " ON M_企業.企業CD = 勤怠締店舗CHK.企業CD "
	xSql = xSql & " AND M_店舗.店舗CD = 勤怠締店舗CHK.店舗CD "
	Select Case Cint(agintScreenId)
	case 3
		xSql = xSql & " INNER join M_SVR担当店舗"
		xSql = xSql & "   ON  M_店舗.企業CD = M_SVR担当店舗.企業CD "
		xSql = xSql & "   AND M_店舗.店舗CD = M_SVR担当店舗.店舗CD "
		xSql = xSql & "   AND M_SVR担当店舗.ﾛｸﾞｲﾝ企業CD=" & session("WK_ComCd")
		xSql = xSql & "   AND M_SVR担当店舗.ﾛｸﾞｲﾝﾕｰｻﾞID='" & session("LogonId") & "' "
	end select

	xSql = xSql & "WHERE"
	xSql = xSql & " M_企業.企業CD = " & agintKigyoCd
'' ----------
	'店舗区分
'2011/03/07 バグ修正 by 山村 店舗区分判定不要
'	xSql = xSql & " AND M_店舗.店舗区分 <= 1"
	'店舗選択
	if trim(agstrSelTenpo) <> "0" then
		Select Case Cint(agintScreenId)
		Case 1,2,3
			xTenpo = split(agstrSelTenpo,",")
			xSql = xSql & " and right('0000000' + convert(varchar,M_店舗.企業CD),8)"
			xSql = xSql & "   + right('000' + convert(varchar,M_店舗.店舗CD),4) in ("			
			for xIdx = 0 to ubound(xTenpo)
				if xIdx <> ubound(xTenpo) then
					xSql = xSql & "'" & trim(xTenpo(xIdx)) & "',"
				else
					xSql = xSql & "'" & trim(xTenpo(xIdx)) & "')"
				end if 
			next					
		Case else
			xSql = xSql & " AND M_店舗.店舗CD IN (" & agstrSelTenpo & ")"
		end select
	else

		Select Case Cint(agintScreenId)
			Case 1
				'FCｼﾞｰ企業対応
				xSql = xSql & " and M_店舗.FCｵｰﾅｰ企業CD = " & Session("wk_ComCD")
			Case 2
				'FCｻﾞｰ企業対応
				If CStr(Trim(Session("wk_ComCD"))) <> CStr(Trim(agintKigyoCd)) Then
					xSql = xSql & " and (M_店舗.FCｻﾞｰ企業CD = " & Session("wk_ComCd") & " and M_店舗.企業CD = " & agintKigyoCd & ") "
				Else
					xSql = xSql & " and M_店舗.企業CD = " & agintKigyoCd
				End If
		End Select
	end if
	xSql = xSql & " ORDER BY "
	xSql = xSql & " M_店舗.店舗CD"
	
	'SQL実行
	select case cfMkArraySearchData(xSql,agintTenpTbCnt,agTenpTb,false)
	case SQL_NG
	'エラー
		call csOutputLogTxt(err.number, "afoutWork1(crw.asp):" & err.Description & "【SQL】" & xSql, "Error","gbr040")
		exit function
	case SQL_DATA_NONE
	'該当データなし
		afoutWork1 = SQL_DATA_NONE
		exit function
		end select

	'---単価設定取得
	if afGetTankaTime = false then
		exit function
	end if
	
	xCnt = 0
	for xIdx = 0 to agintTenpTbCnt - 1
''		agProgcnt = 0
''		agProgval = 0

		'---単価設定取得
		if afSetTankaTime(agTenpTb(T_COL_TENP_CD,xIdx),agTenpTb(T_COL_GYOTAI_CD,xIdx),agTimeKbn,agTimeUp,agTimeDate,agTankaSet,agKihonKbn,agKihonUp) = false then
			exit function
		end if
		
		'一回目：社員、二回目：PA/A
		for xIdx2 = 0 to 1
		
			'---------------------------------------------------------
			'勤怠締月度ｾｯﾄ
			xSimeYm = ""
			'一回目：社員
			if xIdx2 = 0 then 
				
				'企業か店舗で勤怠締済の場合
				if IsNull(agTenpTb(T_COL_K_SIME,xIdx)) = false or IsNull(agTenpTb(T_COL_T_SIME,xIdx)) = false then
					if IsNull(agTenpTb(T_COL_T_SIME,xIdx)) = true then
						xSimeYm = agTenpTb(T_COL_K_SIME,xIdx)
					elseif IsNull(agTenpTb(T_COL_K_SIME,xIdx)) = true then
						xSimeYm = agTenpTb(T_COL_T_SIME,xIdx)
					else
						'店舗月度 >= 企業月度
						if agTenpTb(T_COL_T_SIME,xIdx) >= agTenpTb(T_COL_K_SIME,xIdx) then
							xSimeYm = agTenpTb(T_COL_T_SIME,xIdx)
						else
							xSimeYm = agTenpTb(T_COL_K_SIME,xIdx)
						end if					
					end if
				end if
			
			'二回目：PA/A
			else
		
				'企業か店舗で勤怠締済の場合
				if IsNull(agTenpTb(T_COL_K_SIME_PA,xIdx)) = false or IsNull(agTenpTb(T_COL_T_SIME_PA,xIdx)) = false then
					if IsNull(agTenpTb(T_COL_T_SIME_PA,xIdx)) = true then
						xSimeYm = agTenpTb(T_COL_K_SIME_PA,xIdx)
					elseif IsNull(agTenpTb(T_COL_K_SIME_PA,xIdx)) = true then
						xSimeYm = agTenpTb(T_COL_T_SIME_PA,xIdx)
					else
						'店舗月度 >= 企業月度
						if agTenpTb(T_COL_T_SIME_PA,xIdx) >= agTenpTb(T_COL_K_SIME_PA,xIdx) then
							xSimeYm = agTenpTb(T_COL_T_SIME_PA,xIdx)
						else
							xSimeYm = agTenpTb(T_COL_K_SIME_PA,xIdx)
						end if					
					end if
				end if
		
			end if			
			'---------------------------------------------------------
			
			'データ抽出対象かチェック
			if (xIdx2 = 0 and trim(agintJugyoinKbn) <> "1") or _
					(xIdx2 = 1 and trim(agintJugyoinKbn) <> "0") then 
			
				' 勤怠締済みでかつ日付指定で「月度指定」が、表示所属で「現所属」が選択されている場合
				'2009/01/28 add by kita 応援表示無しの場合　勤怠締め集計からﾚｺｰﾄﾞ表示
				If (xSimeYm <> "" And xSimeYm >= agstrNengetu) And CInt(agintHyoujiSyozoku) = 0 And agintHizukePhase = 0 and agintOuenHyoji = "0" Then

					'勤怠締集計ファイル抽出
					select case afoutWork2(xIdx,xIdx2)
					case SQL_NG
						exit function
					case SQL_SUCCESS
						xCnt = 1
					end select
		
				'勤怠締されていない場合 日付指定が「日付範囲指定」の場合
				else
				
					'勤怠ファイル抽出
					select case afoutWork3(xIdx,xIdx2,xSimeYm)
					case SQL_NG
						exit function
					case SQL_SUCCESS
						xCnt = 1
					end select			
						
				end if
				
			end if
			
		Next
		
		'2009/01/14 add start by kita
		if agintOuenHyoji = "1" then
			'応援ファイル抽出
			select case afoutWorkOuen(xIdx,agintJugyoinKbn)
			case SQL_NG
				exit function
			case SQL_SUCCESS
				xCnt = 1
			end select
		end if
		'2009/01/14 add end   by kita

		agProgcnt = agProgcnt + 18 / agintTenpTbCnt
		if agProgval <> cint(agProgcnt) then
			call csSetPGSTATUS_Bar(cint(agProgcnt) - agProgval)
			agProgval = cint(agProgcnt)
		end if
    Next

	'データ無し
	if xCnt = 0 then
		afoutWork1 = SQL_DATA_NONE
		exit function
	end if
	
	afoutWork1 = SQL_SUCCESS
	
end function

function afoutWork2(inIdx,inSyainKbn)
'************************************************************************
'*  関数名　　: afoutWork2
'*  版数　　　: 001
'*  機能概要　: ワーク作成
'*  引数　　　: inIdx:添字,inSyainKbn:社員区分
'*  戻り値　　: SQL_DATA_NONE･･･ﾃﾞｰﾀ無し,SQL_NG･･･ﾃﾞｰﾀﾍﾞｰｽｴﾗｰ,SQL_SUCCESS…成功
'*  備考　　　:
'*  更新履歴　: 2005/04/04 Ver 001 版数を001とする  by nishimura
'*            : 2010/06/07 Ver 10.6.7 実績がない(実労働=0)の場合に表示されないバグ修正 By M.Iiduka
'************************************************************************
	Dim xSql
	Dim xIdx
	'編集用
	Dim xSyainCd				'社員コード
	Dim xSyainNm				'社員名称
	Dim xSyainKbn				'社員区分
	Dim xJitudo					'実働時間計
	Dim xJinkenhi				'人件費
	Dim xJinkenhiRui			'人件費累計
	Dim xBusyoCd				'部署CD
	Dim xBusyoNm				'部署名称
	Dim xKanriKubunCd			'管理区分CD
	Dim xKanriKubunNm			'管理区分名称
	Dim xShukkinsu              '出勤数
	Dim xYukyusu                '有給数
	Dim xKekkinsu               '欠勤数
	
	'2009/01/14 add start by kita
	Dim xOuenJitudo             'B_応援F.実労働時間
	Dim xOuenTan1               'B_応援F.単価1時間
	Dim xOuenTan2               'B_応援F.単価2時間
	Dim xOuenTan3               'B_応援F.単価3時間
	Dim xOuenTan4               'B_応援F.単価4時間
	Dim xOuenJinkenhi           'B_応援F.人件費
	Dim xOuenJinkenhiRui        '応援Fの人件費累計
	Dim xOuenNisu               '応援回数
	Dim xInsCount               '出力回数
	Redim xOuenDate(3,1)        '日付ﾃﾞｰﾀ格納配列
	'2009/01/14 add end   by kita
	
	on error resume next
	
	afoutWork2 = SQL_NG
	
	'--------------------------------------------------------------------
	'①B_勤怠集計Fから対象データを抽出し、WB_勤怠集計表_従業員別に出力
	'--------------------------------------------------------------------
	xSql = "SELECT "
	xSql = xSql & " B_勤怠締集計F.社員CD"
	xSql = xSql & ",B_勤怠締集計F.氏名"
	xSql = xSql & ",B_勤怠締集計F.社員区分"
	xSql = xSql & ",B_勤怠締集計F.適用区分"
	xSql = xSql & ",B_勤怠締集計F.実労働時間 AS 実労働時間"
	xSql = xSql & ",B_勤怠締集計F.単価1時間 AS 単価1時間"
	xSql = xSql & ",B_勤怠締集計F.単価2時間 AS 単価2時間"
	xSql = xSql & ",B_勤怠締集計F.単価3時間 AS 単価3時間"
	xSql = xSql & ",B_勤怠締集計F.単価4時間 AS 単価4時間"
	xSql = xSql & ",B_勤怠締集計F.早出時間 AS 早出時間"
	xSql = xSql & ",B_勤怠締集計F.残業時間 AS 残業時間"
	xSql = xSql & ",B_勤怠締集計F.深夜時間 AS 深夜時間"
	xSql = xSql & ",B_勤怠締集計F.深夜残業時間 AS 深夜残業時間"
	xSql = xSql & ",B_勤怠締集計F.区分0件数 + B_勤怠締集計F.区分1件数 AS 出勤日数"
	xSql = xSql & ",B_勤怠締集計F.区分3件数 AS 有休"
	xSql = xSql & ",B_勤怠締集計F.区分5件数 AS 欠勤"
	xSql = xSql & ",B_勤怠締集計F.人件費"
	xSql = xSql & ",B_勤怠締集計F.人件費累計"
	xSql = xSql & ",B_勤怠締集計F.基本単価"
	xSql = xSql & ",B_勤怠締集計F.単価1,B_勤怠締集計F.単価2"
	xSql = xSql & ",B_勤怠締集計F.単価3,B_勤怠締集計F.単価4"
	xSql = xSql & ",B_勤怠締集計F.新単価開始日"
	xSql = xSql & ",B_勤怠締集計F.新基本単価"
	xSql = xSql & ",B_勤怠締集計F.新単価1,B_勤怠締集計F.新単価2"
	xSql = xSql & ",B_勤怠締集計F.新単価3,B_勤怠締集計F.新単価4 "
'' --------------
	xSql = xSql & ", isnull(M_社員.部署CD, 0) as 部署CD, isnull(M_部署.部署名称, '') as 部署名称 "
	xSql = xSql & ", isnull(M_社員.管理区分, 0) as 管理区分CD, isnull(M_管理区分.管理区分名称, '') as 管理区分名称 "
'' --------------

	xSql = xSql & "FROM B_勤怠締集計F "
'' --------------
''	xSql = xSql & "LEFT JOIN M_社員 ON"
''	xSql = xSql & " M_社員.企業CD = B_勤怠締集計F.企業CD"
''	xSql = xSql & " AND M_社員.社員CD = B_勤怠締集計F.社員CD "
	xSql = xSql & " left join (select M_社員.企業CD, M_社員.社員CD "
	xSql = xSql & " , case when M_社員.新店舗開始日 is null or M_社員.新店舗開始日 = '9999/99/99' or M_社員.新店舗開始日 > '" & Format(now, "yyyy/mm/dd") & "' "
	xSql = xSql & "		then M_社員.店舗CD else M_社員.新店舗CD end as 店舗CD "
	xSql = xSql & " , case when M_社員.新店舗開始日 is null or M_社員.新店舗開始日 = '9999/99/99' or M_社員.新店舗開始日 > '" & Format(now, "yyyy/mm/dd") & "' "
	xSql = xSql & "		then M_社員.部署CD else M_社員.新部署CD end as 部署CD "
	xSql = xSql & "	, M_社員.管理区分 from M_社員 where 企業CD = " & agintKigyoCd & ") as M_社員 on "
	xSql = xSql & " B_勤怠締集計F.企業CD = M_社員.企業CD and B_勤怠締集計F.社員CD = M_社員.社員CD "
	xSql = xSql & " left join M_部署 on "
	xSql = xSql & " B_勤怠締集計F.企業CD = M_部署.企業CD and M_社員.部署CD = M_部署.部署CD "
	xSql = xSql & " left join M_管理区分 on "
	xSql = xSql & " B_勤怠締集計F.企業CD = M_管理区分.企業CD and M_社員.管理区分 = M_管理区分.管理区分CD "
'' --------------
	
	xSql = xSql & "WHERE"
	xSql = xSql & " B_勤怠締集計F.企業CD = " & agintKigyoCd
	xSql = xSql & " AND B_勤怠締集計F.年月 = '" & agstrNengetu & "'"
	'店舗選択
	xSql = xSql & " and M_社員.店舗CD = " & agTenpTb(T_COL_TENP_CD, inIdx)
''	'月度開始日で所属店舗を判断
''	xSql = xSql & " AND [dbo].[fn_JiTempcd](B_勤怠締集計F.企業CD,B_勤怠締集計F.社員CD"
''	xSql = xSql & " ,CASE WHEN B_勤怠締集計F.社員区分 = 0 THEN '" & agstrDateF & "' ELSE '" & agstrDateFPA & "' END)"
''	xSql = xSql & " = " & agTenpTb(T_COL_TENP_CD,inIdx)
'' --------------
	If CStr(agintBusyoCd) <> "0" Then
		xSql = xSql & " and M_社員.部署CD in (" & agintBusyoCd & ") "
	End If
	' 管理区分
	If CStr(Trim(agintKanriKubunCd)) <> "0" Then
		xSql = xSql & " and M_社員.管理区分 in (" & agintKanriKubunCd & ") "
	End If
'' --------------
	
	'社員区分
	if inSyainKbn = 0 then
		xSql = xSql & " AND B_勤怠締集計F.社員区分 = 0" 
	else
		xSql = xSql & " AND B_勤怠締集計F.社員区分 > 0"
	end if 	

'' add-sta
	xSql = xSql & " and (B_勤怠締集計F.実労働時間 > 0 or (B_勤怠締集計F.区分0件数 + B_勤怠締集計F.区分1件数) > 0"
	xSql = xSql & "      or B_勤怠締集計F.区分3件数 > 0 or B_勤怠締集計F.区分5件数 > 0)"
'' add-end

	xSql = xSql & " ORDER BY "
	xSql = xSql & " B_勤怠締集計F.社員CD,B_勤怠締集計F.適用区分"

	'SQL実行
	select case cfMkArraySearchData(xSql,agintWorkTbCnt,agWorkTb,false)
	case SQL_NG
	'エラー
		call csOutputLogTxt(err.number, "afoutWork2(crw.asp):" & err.Description & "【SQL】" & xSql, "Error","gbr040")
		exit function
	case SQL_DATA_NONE
	'該当データなし or 勤怠締されていない場合
		afoutWork2 = SQL_DATA_NONE
		exit function
	end select
	
    '---初期設定
	xJitudo = 0									'実働時間計
	xJinkenhi = 0								'人件費
	xJinkenhiRui = 0							'人件費累計
	xSyainCd = agWorkTb(W_COL_SYAIN_CD,0)		'社員コード
	xSyainNm = agWorkTb(W_COL_SYAIN_NM,0)		'社員名称
	xSyainKbn = agWorkTb(W_COL_SYAIN_KBN,0)		'社員区分
	xBusyoCd = agWorkTb(W_COL_BUSYO_CD, 0)		'部署CD
	xBusyoNm = agWorkTb(W_COL_BUSYO_NM, 0)		'部署名称
	xKanriKubunCd = agWorkTb(W_COL_KANRI_CD, 0)	'管理区分CD
	xKanriKubunNm = agWorkTb(W_COL_KANRI_NM, 0)	'管理区分名称
	xInsCount = 0                               '出力ﾚｺｰﾄﾞ数 2009/01/14 add by kita
	xShukkinsu = 0                              '出勤数
	xYukyusu = 0                                '有給数
	xKekkinsu = 0                               '欠勤数
	
	Redim agWorkTb_S(5,W_COL_MAX - 1)			'社員用配列
	
	'2009/01/26 add start by kita
	'**社員区分によって検索日付ﾃﾞｰﾀをｾｯﾄ**
	if inSyainKbn = 0 then 
		xOuenDate(KIHON,DATE_FROM) = agstrDateF
		xOuenDate(KIHON,DATE_TO) = agstrDateT
	else
		xOuenDate(KIHON,DATE_FROM) = agstrDateFPA
		xOuenDate(KIHON,DATE_TO) = agstrDateTPA
	end if
	'2009/01/26 add end   by kita
	
	for agWorkIdx = 0 to agintWorkTbCnt - 1 
		
		'◆社員コードブレイク◆
		if cstr(xSyainCd) <> cstr(agWorkTb(W_COL_SYAIN_CD,agWorkIdx)) then
'			If CLng(xJitudo) > 0 Then
			'実働時間ありor出勤・有給・欠勤日数がある
			If CLng(xJitudo) > 0 or _
				CLng(xShukkinsu)>0 or CLng(xYukyusu)>0 or CLng(xKekkinsu)>0 Then
				'実働時間が有る場合のみワーク作成
				if afInsWork(1,agTenpTb(T_COL_TENP_CD,inIdx),agTenpTb(T_COL_TENP_NM,inIdx), _
						xSyainCd,xSyainNm,xSyainKbn,xJitudo,xJinkenhi,xJinkenhiRui,xBusyoCd,xBusyoNm,xKanriKubunCd,xKanriKubunNm) = false then
					exit function
				end if
				xInsCount = clng(xInsCount) + 1  '出力ﾚｺｰﾄﾞ数 2009/01/14 add by kita
			End If
			
			'2009/01/14 add start by kita 応援ﾃﾞｰﾀ作成処理
			'①応援表示有りのとき
			if agintOuenHyoji = "1" then
											
				'**B_応援Fから対象ﾃﾞｰﾀを取得する**
				if afGetOuenData(agintKigyoCd,agTenpTb(T_COL_TENP_CD,inIdx),xSyainCd,xOuenDate(KIHON,DATE_FROM),xOuenDate(KIHON,DATE_TO),inSyainKbn, _ 
				     xOuenJitudo,xOuenTan1,xOuenTan2,xOuenTan3,xOuenTan4,xOuenJinkenhi,xOuenNisu) = true then
								
					'**応援人件費累計取得**
					xOuenJinkenhiRui = afGetJinkenhikeiOuen(agintKigyoCd,0,xSyainCd,mid(agstrNengetu,1,4),xOuenDate(KIHON,DATE_TO),1)
					if xOuenJinkenhiRui = "" then
						exit function
					end if
						
					'**応援ﾃﾞｰﾀﾜｰｸ作成及び実労働時間更新処理**
					if afInsWorkOuen(agTenpTb(T_COL_TENP_CD,inIdx),agTenpTb(T_COL_TENP_NM,inIdx), _
						xSyainCd,xSyainNm,xSyainKbn,xJitudo,xOuenJitudo,xOuenTan1,xOuenTan2,xOuenTan3,xOuenTan4,_
						xOuenNisu,xOuenJinkenhi,xOuenJinkenhiRui,agTenpTb(T_COL_TENP_CD,inIdx),agTenpTb(T_COL_TENP_NM,inIdx), _ 
						xBusyoCd,xBusyoNm,xKanriKubunCd,xKanriKubunNm,1,"B_勤怠締集計F") = false then
						exit function
					end if
					xInsCount = xInsCount + 1
				
				end if
			end if
			'2009/01/14 add end   by kita

			xJitudo = 0											'実働時間計
			xJinkenhi = 0										'人件費
			xJinkenhiRui = 0									'人件費累計
			xSyainCd = agWorkTb(W_COL_SYAIN_CD,agWorkIdx)		'社員コード
			xSyainNm = agWorkTb(W_COL_SYAIN_NM,agWorkIdx)		'社員名称
			xSyainKbn = agWorkTb(W_COL_SYAIN_KBN,agWorkIdx)		'社員区分
			xBusyoCd = agWorkTb(W_COL_BUSYO_CD, agWorkIdx)		'部署CD
			xBusyoNm = agWorkTb(W_COL_BUSYO_NM, agWorkIdx)		'部署名称
			xKanriKubunCd = agWorkTb(W_COL_KANRI_CD, agWorkIdx)	'管理区分CD
			xKanriKubunNm = agWorkTb(W_COL_KANRI_NM, agWorkIdx)	'管理区分名称
			Redim agWorkTb_S(5,W_COL_MAX - 1)					'社員用配列
			'2009/01/14 add start by kita
			xOuenJitudo = 0                                     '実働時間計応援
			xOuenTan1 = 0                                       '単価1時間応援
			xOuenTan2 = 0                                       '単価2時間応援
			xOuenTan3 = 0                                       '単価3時間応援
			xOuenTan4 = 0                                       '単価4時間応援
			xOuenNisu = 0                                       '出勤日数応援
			xOuenJinkenhi = 0                                   '人件費応援
			xOuenJinkenhiRui = 0                                '人件費累計応援
			'2009/01/14 add end   by kita 
			xShukkinsu = 0                                      '出勤数
			xYukyusu = 0                                        '有給数
			xKekkinsu = 0                                       '欠勤数
			
		end if		
		
		'------------------------------[配列編集]------------------------------
		for xIdx = 0 to W_COL_MAX - 1
			agWorkTb_S(cint(agWorkTb(W_COL_TEKIYO_KBN,agWorkIdx)),xIdx) = agWorkTb(xIdx,agWorkIdx)
		next
		
		'------------------------------[集計処理]------------------------------
		xJitudo = xJitudo + ccur(agWorkTb(W_COL_JITUDO,agWorkIdx))
		xJinkenhi = xJinkenhi + ccur(agWorkTb(W_COL_JINKENHI,agWorkIdx))
		xJinkenhiRui = xJinkenhiRui + ccur(agWorkTb(W_COL_JINKENHIKEI,agWorkIdx))
		xShukkinsu = xShukkinsu + ccur(agWorkTb(W_COL_SYUKINSU,agWorkIdx))
		xYukyusu = xYukyusu + ccur(agWorkTb(W_COL_YUKYUSU,agWorkIdx))
		xKekkinsu = xKekkinsu + ccur(agWorkTb(W_COL_KEKKINSU,agWorkIdx))
		
	next
	
	'◆終了処理◆
'	If CLng(xJitudo) > 0 Then
	'実働時間ありor出勤・有給・欠勤日数がある
	If CLng(xJitudo) > 0 or _
		CLng(xShukkinsu)>0 or CLng(xYukyusu)>0 or CLng(xKekkinsu)>0 Then
		'実働時間が有る場合のみワーク作成
		if afInsWork(1,agTenpTb(T_COL_TENP_CD,inIdx),agTenpTb(T_COL_TENP_NM,inIdx), _
				xSyainCd,xSyainNm,xSyainKbn,xJitudo,xJinkenhi,xJinkenhiRui,xBusyoCd,xBusyoNm,xKanriKubunCd,xKanriKubunNm) = false then
			exit function
		end if
		xInsCount = clng(xInsCount) + 1  '出力ﾚｺｰﾄﾞ数 2009/01/14 add by kita
	'2009/01/14 dell end  by kita 
	'' add-sta 2007/02/27
	'Else
		'afoutWork2 = SQL_DATA_NONE
		'Exit Function
	'' add-end 2007/02/27
	'2009/01/14 dell end  by kita 
	End If
	
	'2009/01/14 add start by kita 応援ﾃﾞｰﾀ作成処理
	'①応援表示有りのとき
	if agintOuenHyoji = "1" then
	
		'**B_応援Fから対象ﾃﾞｰﾀを取得する**
		if afGetOuenData(agintKigyoCd,agTenpTb(T_COL_TENP_CD,inIdx),xSyainCd,xOuenDate(KIHON,DATE_FROM),xOuenDate(KIHON,DATE_TO),inSyainKbn, _ 
		                 xOuenJitudo,xOuenTan1,xOuenTan2,xOuenTan3,xOuenTan4,xOuenJinkenhi,xOuenNisu) = true then
			
			'**応援人件費累計取得**
			xOuenJinkenhiRui = afGetJinkenhikeiOuen(agintKigyoCd,0,xSyainCd,mid(agstrNengetu,1,4),xOuenDate(KIHON,DATE_TO),1)
			if xOuenJinkenhiRui = "" then
				exit function
			end if

			'**応援ﾃﾞｰﾀﾜｰｸ作成及び実労働時間更新処理**
			if afInsWorkOuen(agTenpTb(T_COL_TENP_CD,inIdx),agTenpTb(T_COL_TENP_NM,inIdx), _
					xSyainCd,xSyainNm,xSyainKbn,xJitudo,xOuenJitudo,xOuenTan1,xOuenTan2,xOuenTan3,xOuenTan4,_
					xOuenNisu,xOuenJinkenhi,xOuenJinkenhiRui,agTenpTb(T_COL_TENP_CD,inIdx),agTenpTb(T_COL_TENP_NM,inIdx),_
					xBusyoCd,xBusyoNm,xKanriKubunCd,xKanriKubunNm,1,"B_勤怠締集計F") = false then
				exit function
				xInsCount = clng(xInsCount) + 1
			end if                
		                 
		elseif clng(xInsCount) =< 0 Then
			afoutWork2 = SQL_DATA_NONE
			exit Function
		end if
	else
	'②応援表示無しのとき
		If clng(xInsCount) =< 0 Then
			afoutWork2 = SQL_DATA_NONE
			exit Function
		end if
	end if
	'2009/01/14 add end   by kita

	afoutWork2 = SQL_SUCCESS
	
end function

function afInsWork(inOutKbn,inTenpCd,inTenpNm,inSyainCd,inSyainNm,inSyainKbn,inJitudo,inJinkenhi,inJinkenhiRui,inBusyoCd,inBusyoNm,inKanriCd,inKanriNm)
'************************************************************************
'*  関数名　　: afInsWork
'*  版数　　　: 001
'*  機能概要　: ワーク挿入
'*  引数　　　: inOutKbn:0:B_勤怠Fから出力,1:B_勤怠締集計Fから出力
'*      　　　: inTenpCd:店舗コード,inTenpNm:店舗名称
'*      　　　: inSyainCd:社員コード,inSyainNm:社員名称
'*      　　　: inSyainKbn:社員区分,inJitudo:実労働時間
'*      　　　: inJinkenhi:人件費,inJinkenhiRui:人件費累計
'*      　　　: inBusyoCd:部署CD, inBusyoNm:部署名称
'*      　　　: inKanriCd:管理区分CD, inKanriNm:管理区分名称
'*  戻り値　　: True:成功,False:失敗
'*  備考　　　:
'*  更新履歴　: 2005/04/04 Ver 001 版数を001とする  by nishimura
'*            : 2009/01/13 Rev 9.1.13 応援入力支援機能追加 by 北原
'*  更新履歴　: 2009/05/08 Rev 9.5.8 丸一日応援(他店からの応援)に行ったデータがある場合エラーとなる不具合修正 by M.Iiduka
'************************************************************************
	Dim xSql
	Dim xIdx
	Dim xIdx2
	Dim xCnt
	Dim xKihon
	Dim xTanka(3)
	Dim xYm_Fr
	Dim xYm_To
	Dim xYmd_Fr
	Dim xYmd_To
	Dim xInsertOn
	Dim xHizuke
	
	afInsWork = false
	
	on error resume next
	
	xCnt = 0
	
	'月度／日付範囲の表示内容
	if agintHizukePhase = 0 then
		xHizuke =  left(agstrNengetu,4) & "年" & mid(agstrNengetu,6,2) & "月度"
	else
		xHizuke =  left(agstrHizuke_Start,4) & "年" & mid(agstrHizuke_Start,6,2) & "月" & _
					mid(agstrHizuke_Start,9,2) & "日(" & weekdayname(weekday(agstrHizuke_Start),true) & ") ～ " & _
					left(agstrHizuke_End,4) & "年" & mid(agstrHizuke_End,6,2) & "月" & _
					mid(agstrHizuke_End,9,2) & "日(" & weekdayname(weekday(agstrHizuke_End),true) & ")" 
	end if
	
	'基本～SP3
	for xIdx = 0 to 5
		
		xInsertOn = 0
		
		'--------------------------------------------------------------------------------
		'SP設定がされているが、SP日付が出力月度に含まれない場合は、画面表示しない。
		if xIdx >= 3 then
			
			if agTankaSet(xIdx,0) = 1 then		'単価時間が設定されている場合
				
				if cstr(inSyainKbn) = "0" then	'社員
					xYm_Fr = mid(agstrDateF,6,5)
					xYm_To = mid(agstrDateT,6,5)
					xYmd_Fr = agstrDateF
					xYmd_To = agstrDateT
				else							'PA/A
					xYm_Fr = mid(agstrDateFPA,6,5)
					xYm_To = mid(agstrDateTPA,6,5)
					xYmd_Fr = agstrDateFPA
					xYmd_To = agstrDateTPA
				end if
				
				'月度開始日 < 月度終了日
				if xYm_Fr < xYm_To or xYmd_Fr = xYmd_To then
					'SP開始日 > SP終了日(年跨ぎ) 
					if agTimeDate(xIdx,0) > agTimeDate(xIdx,1) then
						' 月度開始日から月度終了日までの間にSP開始日かSP終了日が含まれているか
						If (xYm_Fr <= agTimeDate(xIdx, 1) And agTimeDate(xIdx, 1) <= xYm_To) Or (xYm_Fr <= agTimeDate(xIdx, 0) And agTimeDate(xIdx, 0) <= xYm_To) Then
							xInsertOn = 1
						end if
					else
						'(SP開始日<=月度開始日<=SP終了日 又は SP開始日<=月度終了日<=SP終了日)
						'  又は  (月度開始日<=SP開始日<=月度終了日 又は 月度開始日<=SP終了日<=月度終了日)
						If ((agTimeDate(xIdx, 0) <= xYm_Fr And xYm_Fr <= agTimeDate(xIdx, 1)) Or (agTimeDate(xIdx, 0) <= xYm_To And xYm_To <= agTimeDate(xIdx, 1))) _
								Or ((xYm_Fr <= agTimeDate(xIdx, 0) And agTimeDate(xIdx, 0) <= xYm_To) Or (xYm_Fr <= agTimeDate(xIdx, 1) And agTimeDate(xIdx, 1) <= xYm_To)) Then
							xInsertOn = 1
						End If
					end if
				'月度開始日 > 月度終了日(年跨ぎ)
				else
					'SP開始日 > SP終了日(年跨ぎ) 
					if agTimeDate(xIdx,0) > agTimeDate(xIdx,1) then
						xInsertOn = 1
					'月度開始日 <= SP開始日 又は SP終了日 <= 月度終了日
					elseif xYm_Fr <= agTimeDate(xIdx,0) or agTimeDate(xIdx,1) <= xYm_To then
						xInsertOn = 1
					end if
				end if
				
			end if
		
		else
			xInsertOn = agTankaSet(xIdx,0) 		'単価時間設定
		end if
		
		If inOutKbn = 1 And CStr(agWorkTb_S(xIdx, W_COL_TEKIYO_KBN)) = CStr(xIdx) Then
			' B_勤怠締集計Fからの参照データでデータが存在する適用日のみ表示する
			xInsertOn = 1
		End IF
		
		'2009/03/03 dell start by kita 時間設定があるレコードは表示する
		''2009/01/22 add start by kita ﾜｰｸにﾃﾞｰﾀがｾｯﾄされていない場合、INSERT処理を行わない	
		''if agWorkTb_S(xIdx,W_COL_SYAIN_CD)="" then
		''	xInsertOn = 0
		''end if
		''2009/01/22 add end   by kita
		'2009/03/03 dell end   by kita
				
		'--------------------------------------------------------------------------------
		
		if xInsertOn = 1 then					'単価時間が設定されている場合	
		
			xSql = "INSERT INTO [SVB_勤怠集計表_従業員]("
			xSql = xSql & "[SESSIONID], [作成日時],"
			xSql = xSql & "[企業CD], "'[企業名称], "
			xSql = xSql & "[店舗CD], [店舗名称], "
			xSql = xSql & "[部署CD], [部署名称], "
			xSql = xSql & "[月度], "
			xSql = xSql & "[社員CD], [氏名], "
			xSql = xSql & "[社員区分], [社員区分名], "
			xSql = xSql & "[管理区分], [管理区分名称], "
			xSql = xSql & "[適用区分], [適用区分名], "
			xSql = xSql & "[出力行№], "
			xSql = xSql & "[実労働時間], "
			xSql = xSql & "[単価1時間], [単価2時間], [単価3時間], [単価4時間], "
			xSql = xSql & "[単価1], [単価2], [単価3], [単価4], "
			xSql = xSql & "[早出時間], [残業時間], [深夜時間], [深夜残業時間], "
			xSql = xSql & "[出勤日数], [有休日数], [欠勤日数], "
			xSql = xSql & "[人件費], [人件費累計], " 
			'xSql = xSql & "[ﾛｸﾞｲﾝ企業CD], [ﾛｸﾞｲﾝ企業名称], "
			xSql = xSql & "[応援区分] "
			xSql = xSql & ") VALUES ("
	
			xSql = xSql & "'" & agstrSessionID & "','" & agstrDateTime & "',"
			xSql = xSql & agintKigyoCd & ","
			'xSql = xSql & "'" & agTenpTb(0,T_COL_KIGYO_NM) & "',"
			xSql = xSql & inTenpCd & ","
			xSql = xSql & "'" & inTenpNm & "',"
			xSql = xSql & inBusyoCd & ",'" & inBusyoNm & "',"
			xSql = xSql & "'" & xHizuke & "',"
			xSql = xSql & inSyainCd & ","
			xSql = xSql & "'" & inSyainNm & "',"
			'社員区分
			xSql = xSql & inSyainKbn & ","
			xSql = xSql & "'" & afgetSyaKbnNm(inSyainKbn) & "',"
			'管理区分
			xSql = xSql & inKanriCd & ",'" & inKanriNm & "',"
			'適用区分
			xSql = xSql & xIdx & ","
			xSql = xSql & "'" & afgetTekiyoNm(xIdx) & "',"
			'出力行№
			xSql = xSql & xCnt & ","
			'実働時間
			xSql = xSql & inJitudo & ","
			'単価時間1～4
			if agWorkTb_S(xIdx,W_COL_TAN1) = "" then
				xSql = xSql & "NULL,NULL,NULL,NULL,"
			else
				
				'--------------------------------------------
				'基本単価取得
				'--------------------------------------------
				'月度開始日と新単価開始日を比較
				if inSyainKbn = "0" and agstrDateF >= cstr(agWorkTb_S(xIdx,W_COL_S_TANKIA_DATE)) or _
						inSyainKbn <> "0" and agstrDateFPA >= cstr(agWorkTb_S(xIdx,W_COL_S_TANKIA_DATE)) then
					'新単価から計算
					xKihon = agWorkTb_S(xIdx,W_COL_S_KIHON)
					xTanka(0) = agWorkTb_S(xIdx,W_COL_S_TANKA1)
					xTanka(1) = agWorkTb_S(xIdx,W_COL_S_TANKA2)
					xTanka(2) = agWorkTb_S(xIdx,W_COL_S_TANKA3)
					xTanka(3) = agWorkTb_S(xIdx,W_COL_S_TANKA4)
				else
					'単価から計算
					xKihon = agWorkTb_S(xIdx,W_COL_KIHON)
					xTanka(0) = agWorkTb_S(xIdx,W_COL_TANKA1)
					xTanka(1) = agWorkTb_S(xIdx,W_COL_TANKA2)
					xTanka(2) = agWorkTb_S(xIdx,W_COL_TANKA3)
					xTanka(3) = agWorkTb_S(xIdx,W_COL_TANKA4)
				end if
				
				If CCur(agWorkTb_S(xIdx, W_COL_TAN1)) <> "" Then
					xSql = xSql & agWorkTb_S(xIdx,W_COL_TAN1) & ","
				Else
					xSql = xSql & " null, "
				End If

				'単価時間が設定されている場合
				if (inOutKbn = 1 and agTankaSet(xIdx, 1) = 1) or ccur(agWorkTb_S(xIdx,W_COL_TAN2)) > 0 or _
						(inOutKbn = 0 and agTankaSet(xIdx,1) = 1) or ccur(agWorkTb_S(xIdx,W_COL_TAN2)) > 0 then
					xSql = xSql & agWorkTb_S(xIdx,W_COL_TAN2) & ","
				else
					xSql = xSql & "NULL,"
				end if
				if (inOutKbn = 1 and agTankaSet(xIdx, 2) = 1) or ccur(agWorkTb_S(xIdx,W_COL_TAN3)) > 0 or _
						(inOutKbn = 0 and agTankaSet(xIdx,2) = 1) or ccur(agWorkTb_S(xIdx,W_COL_TAN3)) > 0 then
					xSql = xSql & agWorkTb_S(xIdx,W_COL_TAN3) & ","
				else
					xSql = xSql & "NULL,"
				end if
				if (inOutKbn = 1 and agTankaSet(xIdx, 3) = 1) or ccur(agWorkTb_S(xIdx,W_COL_TAN4)) > 0 or _
						(inOutKbn = 0 and agTankaSet(xIdx,3) = 1) or ccur(agWorkTb_S(xIdx,W_COL_TAN4)) > 0 then
					xSql = xSql & agWorkTb_S(xIdx,W_COL_TAN4) & ","
				else
					xSql = xSql & "NULL,"
				end if
			end if
			
			if agWorkTb_S(xIdx,W_COL_S_KIHON) = "" then
				xSql = xSql & "NULL,NULL,NULL,NULL,"
			else
				
				'--------------------------------------------
				'単価計算
				'--------------------------------------------
				
				'基本単価設定(B_勤怠Fを抽出時)
				if inOutKbn = 0 then
					'Up率
					if agKihonKbn(xIdx) = "1" then
						xKihon = ccur(xKihon) * (1 + ccur(agKihonUp(xIdx)))
					'Up額
					else
						xKihon = ccur(xKihon) + ccur(agKihonUp(xIdx))
					end if	
								
					for xIdx2 = 0 to 3
						if xTanka(xIdx2) = "0" then
							'Up率
							if agTimeKbn(xIdx,xIdx2) = "1"  then
								xTanka(xIdx2) = ccur(xKihon) * (1 + ccur(agTimeUp(xIdx,xIdx2)))
							'Up額
							else
								xTanka(xIdx2) = ccur(xKihon) + ccur(agTimeUp(xIdx,xIdx2))
							end if
						end if
					next
					for xIdx2 = 0 to 3
						'単価時間が設定されている場合
						if agTankaSet(xIdx,xIdx2) = 1 then			
							xSql = xSql & xTanka(xIdx2) & ","
						else
							xSql = xSql & "NULL,"
						end if
					next
				
				'(B_勤怠締集計Fを抽出時)
				else
					for xIdx2 = 0 to 3
						'単価時間が設定されている場合
''						if agTankaSet(xIdx,xIdx2) = 1 then			
						if ccur(xTanka(xIdx2)) > 0 then			
							xSql = xSql & xTanka(xIdx2) & ","
						else
							xSql = xSql & "NULL,"
						end if
					next
				end if

			end if
			'早出時間～欠勤日数
			if agWorkTb_S(xIdx,W_COL_HAYADE) = "" then
				xSql = xSql & "NULL,NULL,NULL,NULL,NULL,NULL,NULL,"
			else
				xSql = xSql & agWorkTb_S(xIdx,W_COL_HAYADE) & ","
				xSql = xSql & agWorkTb_S(xIdx,W_COL_ZANGYO) & ","
				xSql = xSql & agWorkTb_S(xIdx,W_COL_SINYA) & ","
				xSql = xSql & agWorkTb_S(xIdx,W_COL_SINZAN) & ","
				xSql = xSql & agWorkTb_S(xIdx,W_COL_SYUKINSU) & ","
				xSql = xSql & agWorkTb_S(xIdx,W_COL_YUKYUSU) & ","
				xSql = xSql & agWorkTb_S(xIdx,W_COL_KEKKINSU) & ","				
			end if
			'人件費
			xSql = xSql & inJinkenhi & ","
			'人件費累計
			xSql = xSql & inJinkenhiRui & ", "
			' ﾛｸﾞｲﾝ企業CD, ﾛｸﾞｲﾝ企業名称
			'xSql = xSql & ", " & Session("wk_ComCD") & ", '" & Session("wk_ComName") & "',"
			'応援区分
			xSql = xSql & "0 "
			xSql = xSql & ")"
	
			objConn.execute xSql,xCnt
	
			'エラー
			if err<>0 then
				call csOutputLogTxt(err.number, "afInsWork(crw.asp):" & err.Description & "【SQL】" & xSql, "Error","gbr040")
				exit Function
			end if	
		
		end if
		
	next
	
	afInsWork = True
	
end function

function afoutWork3(inIdx,inSyainKbn,inSimeYm)
'************************************************************************
'*  関数名　　: afoutWork3
'*  版数　　　: 001
'*  機能概要　: ワーク作成
'*  引数　　　: inIdx:添字,inSyainKbn:社員区分,inSimeYm:勤怠締済月度
'*  戻り値　　: SQL_DATA_NONE･･･ﾃﾞｰﾀ無し,SQL_NG･･･ﾃﾞｰﾀﾍﾞｰｽｴﾗｰ,SQL_SUCCESS…成功
'*  備考　　　:
'*  更新履歴　: 2005/04/04 Ver 001 版数を001とする  by nishimura
'*            : 2009/01/13 Rev 9.1.13 応援入力支援機能追加 by 北原
'*            : 2010/01/05 Rev 10.1.5 年跨ぎのSP設定がある場合の日付範囲バグ修正 by M.Iiduka
'*            : 2010/06/07 Ver 10.6.7 実績がない(実労働=0)の場合に表示されないバグ修正 By M.Iiduka
'************************************************************************
	Dim xSql
	Dim xIdx
	Dim xIdx2
	'編集用
	Dim xSyainCd				'社員コード
	Dim xSyainNm				'社員名称
	Dim xSyainKbn				'社員区分
	Dim xJitudo					'実働時間計
	Dim xJinkenhi				'人件費
	Dim xJinkenhiRui			'人件費累計
	Dim xBusyoCd				'部署CD
	Dim xBusyoNm				'部署名称
	Dim xKanriKubunCd			'管理区分CD
	Dim xKanriKubunNm			'管理区分名称
	Dim xDateFr					'特殊日付Fr
	Dim xDateTo					'特殊日付To
	Dim xShukkinsu              '出勤数
	Dim xYukyusu                '有給数
	Dim xKekkinsu               '欠勤数
	
	'2009/01/14 add start by kita
	Dim xOuenJitudo             'B_応援F.実労働時間
	Dim xOuenTan1               'B_応援F.単価1時間
	Dim xOuenTan2               'B_応援F.単価2時間
	Dim xOuenTan3               'B_応援F.単価3時間
	Dim xOuenTan4               'B_応援F.単価4時間
	Dim xOuenJinkenhi           'B_応援F.人件費
	Dim xOuenJinkenhiRui        '応援Fの人件費累計
	Dim xOuenNisu               '応援回数
	Dim xInsCount               '出力回数
	Redim xOuenDate(3,1)        '日付ﾃﾞｰﾀ格納配列
	'2009/01/14 add end   by kita
	
	afoutWork3 = SQL_NG
	
	on error resume next
	
	'--------------------------------------------------------------------
	'②WB_勤怠集計表_従業員別に店舗データがない場合(勤怠未締)、
	'  B_勤怠Fから対象データを抽出、ワークに出力
	'--------------------------------------------------------------------

	xSql = ""

	'0:基本～日祝日、1:SP1、2:SP2、3:SP3
	for xIdx = 0 to 3
		
		'0:基本～日祝日、SP設定がある時に抽出
		if xIdx = 0 or (xIdx > 0 and agTankaSet(2 + xIdx,0) = 1) then
			
			if xIdx > 0 then
				xSql = xSql & " UNION "
			end if
			
			xSql = xSql & "SELECT"
			xSql = xSql & " B_勤怠F.社員CD"
			xSql = xSql & ",M_社員.氏名"
			xSql = xSql & ",M_社員.社員区分"
			
			'(適用区分)
			if xIdx = 0 then
				'日・祝日設定がある場合
				if agTankaSet(2,0) = 1 then
					xSql = xSql & ",CASE WHEN M_祝祭日.年月日 IS NOT NULL THEN 2 ELSE"
					xSql = xSql & " CASE WHEN DATEPART(WEEKDAY, B_勤怠F.年月日) = 1 THEN 2 ELSE "
				else
					xSql = xSql & ",CASE WHEN M_祝祭日.年月日 IS NOT NULL THEN 0 ELSE"
					xSql = xSql & " CASE WHEN DATEPART(WEEKDAY, B_勤怠F.年月日) = 1 THEN 0 ELSE "
				end if
				'土曜設定がある場合
				if agTankaSet(1,0) = 1 then
					xSql = xSql & " CASE WHEN DATEPART(WEEKDAY, B_勤怠F.年月日) = 7 THEN 1 ELSE"
				else
					xSql = xSql & " CASE WHEN DATEPART(WEEKDAY, B_勤怠F.年月日) = 7 THEN 0 ELSE"
				end if
				xSql = xSql & " 0 END END END "
			else
				xSql = xSql & "," & xIdx + 2
			end if
			xSql = xSql & " AS 適用区分"

			xSql = xSql & ",SUM(ISNULL(B_勤怠F.実労働時間,0)) AS 実労働時間"			
			xSql = xSql & ",SUM(ISNULL(B_勤怠F.単価1時間,0)) AS 単価1時間"			
			xSql = xSql & ",SUM(ISNULL(B_勤怠F.単価2時間,0)) AS 単価2時間"			
			xSql = xSql & ",SUM(ISNULL(B_勤怠F.単価3時間,0)) AS 単価3時間"			
			xSql = xSql & ",SUM(ISNULL(B_勤怠F.単価4時間,0)) AS 単価4時間"			
			xSql = xSql & ",SUM(ISNULL(B_勤怠F.早出時間,0)) AS 早出時間"			
			xSql = xSql & ",SUM(ISNULL(B_勤怠F.残業時間,0)) AS 残業時間"			
			xSql = xSql & ",SUM(ISNULL(B_勤怠F.深夜時間,0)) AS 深夜時間"			
			xSql = xSql & ",SUM(ISNULL(B_勤怠F.深夜残業時間,0)) AS 深夜残業時間"			
			xSql = xSql & ",COUNT(出勤日数F.勤務区分) AS 出勤"
			xSql = xSql & ",COUNT(有休日数F.勤務区分) AS 有休"
			xSql = xSql & ",COUNT(欠勤日数F.勤務区分) AS 欠勤"
			xSql = xSql & ",SUM(ISNULL(B_勤怠F.人件費,0)) AS 人件費"
			xSql = xSql & ",0 AS 人件費累計"
			xSql = xSql & ",M_社員.基本単価"
			xSql = xSql & ",M_社員.単価1,M_社員.単価2"
			xSql = xSql & ",M_社員.単価3,M_社員.単価4"
			xSql = xSql & ",M_社員.新単価開始日"
			xSql = xSql & ",M_社員.新基本単価"
			xSql = xSql & ",M_社員.新単価1,M_社員.新単価2"
			xSql = xSql & ",M_社員.新単価3,M_社員.新単価4 "
'' ---------------
			If CInt(agintHyoujiSyozoku) = 0 Then
				' 「現所属」が選択されてい場合
				xSql = xSql & ", isnull(M_社員.部署CD, 0) as 部署CD, isnull(M_部署.部署名称, '') as 部署名称 "
			Else
				' 「実績入力」が選択されている場合
				xSql = xSql & ", isnull(B_勤怠F.部署CD, 0) as 部署CD, isnull(M_部署.部署名称, '') as 部署名称 "
			End If
			xSql = xSql & ", isnull(M_社員.管理区分, 0) as 管理区分CD, isnull(M_管理区分.管理区分名称, '') as 管理区分名称 "
'' ---------------			
			xSql = xSql & ",B_勤怠F.企業CD as 企業CD "
			xSql = xSql & "FROM B_勤怠F "
			If CInt(agintHyoujiSyozoku) = 0 Then
				' 「現所属」が選択されてい場合
				xSql = xSql & " left join (select 企業CD, 社員CD, 氏名, 社員区分, 基本単価, 単価1, 単価2 "
				xSql = xSql & " , 単価3, 単価4, 新単価開始日, 新基本単価, 新単価1, 新単価2, 新単価3, 新単価4, 管理区分 "
				xSql = xSql & " , case when 新店舗開始日 is null or 新店舗開始日 = '9999/99/99' or 新店舗開始日 > '" & Format(now, "yyyy/mm/dd") & "' "
				xSql = xSql & "		then 部署CD else 新部署CD end as 部署CD "
				xSql = xSql & " , case when 新店舗開始日 is null or 新店舗開始日 = '9999/99/99' or 新店舗開始日 > '" & Format(now, "yyyy/mm/dd") & "' "
				xSql = xSql & "		then 店舗CD else 新店舗CD end as 店舗CD "
				xSql = xSql & " from M_社員) as M_社員 on "
			Else
				' 「実績入力」が選択されている場合
				xSql = xSql & "LEFT JOIN M_社員 ON"
			End If
			xSql = xSql & " B_勤怠F.企業CD = M_社員.企業CD"
			xSql = xSql & " AND B_勤怠F.社員CD = M_社員.社員CD "
			xSql = xSql & "LEFT JOIN M_祝祭日 ON"
			xSql = xSql & " M_祝祭日.年月日 = B_勤怠F.年月日 "
			xSql = xSql & "LEFT JOIN"
			xSql = xSql & " (SELECT 企業CD,社員CD,年月日,勤務区分"
			xSql = xSql & " FROM B_勤怠F "
			xSql = xSql & " WHERE 勤務区分 <= 1"
			xSql = xSql & " ) AS 出勤日数F ON"
			xSql = xSql & " 出勤日数F.企業CD = B_勤怠F.企業CD"
			xSql = xSql & " AND 出勤日数F.社員CD = B_勤怠F.社員CD"
			xSql = xSql & " AND 出勤日数F.年月日 = B_勤怠F.年月日 "
			xSql = xSql & "LEFT JOIN"
			xSql = xSql & " (SELECT 企業CD,社員CD,年月日,勤務区分"
			xSql = xSql & " FROM B_勤怠F"
			xSql = xSql & " WHERE 勤務区分 = 3"
			xSql = xSql & " ) AS 有休日数F ON"
			xSql = xSql & " 有休日数F.企業CD = B_勤怠F.企業CD"
			xSql = xSql & " AND 有休日数F.社員CD = B_勤怠F.社員CD"
			xSql = xSql & " AND 有休日数F.年月日 = B_勤怠F.年月日 "
			xSql = xSql & "LEFT JOIN"
			xSql = xSql & " (SELECT 企業CD,社員CD,年月日,勤務区分"
			xSql = xSql & " FROM B_勤怠F"
			xSql = xSql & " WHERE 勤務区分 = 5"
			xSql = xSql & " ) AS 欠勤日数F ON"
			xSql = xSql & " 欠勤日数F.企業CD = B_勤怠F.企業CD"
			xSql = xSql & " AND 欠勤日数F.社員CD = B_勤怠F.社員CD"
			xSql = xSql & " AND 欠勤日数F.年月日 = B_勤怠F.年月日 "
''----------------
			xSql = xSql & " left join (select * from M_部署 where 企業CD = " & agintKigyoCd & ") as M_部署 on "
			If CInt(agintHyoujiSyozoku) = 0 Then
				' 「現所属」が選択されてい場合
				xSql = xSql & " B_勤怠F.企業CD = M_部署.企業CD and M_社員.部署CD = M_部署.部署CD "
			Else
				' 「実績入力」が選択されている場合
				xSql = xSql & " B_勤怠F.企業CD = M_部署.企業CD and B_勤怠F.部署CD = M_部署.部署CD "
			End If
			xSql = xSql & " left join (select * from M_管理区分 where 企業CD = " & agintKigyoCd & ") as M_管理区分 on "
			xSql = xSql & " B_勤怠F.企業CD = M_管理区分.企業CD and M_社員.管理区分 = M_管理区分.管理区分CD "
''----------------
			
			xSql = xSql & "WHERE"
			xSql = xSql & " B_勤怠F.企業CD = " & agintKigyoCd
'' chg-sta 2006/06/06
			If CLng(agintHyoujiSyozoku) = 0 Then
				' 現所属の場合
				xSql = xSql & " and M_社員.店舗CD = " & agTenpTb(T_COL_TENP_CD, inIdx)
			Else
				' 入力実績の場合
				xSql = xSql & " AND B_勤怠F.店舗CD = " & agTenpTb(T_COL_TENP_CD,inIdx)
			End If
'' chg-end 2006/06/06
			'社員区分
			if inSyainKbn = 0 then
				xSql = xSql & " AND M_社員.社員区分 = 0" 
			else
				xSql = xSql & " AND M_社員.社員区分 > 0"
			end if 	
			'勤務区分
			xSql = xSql & " AND B_勤怠F.勤務区分 <> 2"
'' ---------------
			' 部署
			If CStr(Trim(agintBusyoCd)) <> "0" Then
'				xSql = xSql & " and M_社員.部署CD in (" & agintBusyoCd & ") "
				If CLng(agintHyoujiSyozoku) = 0 Then
					' 現所属の場合
					xSql = xSql & " and M_社員.部署CD in (" & agintBusyoCd & ") "
				Else
					' 入力実績の場合
					xSql = xSql & " AND B_勤怠F.部署CD in (" & agintBusyoCd & ") "
				End If
			End If
			' 管理区分
			If CStr(Trim(agintKanriKubunCd)) <> "0" Then
				xSql = xSql & " and M_社員.管理区分 in (" & agintKanriKubunCd & ") "
			End If
'' ---------------
			
			'対象月度の日付範囲
			if inSyainKbn = 0 then		'社員
				xSql = xSql & " AND B_勤怠F.年月日 BETWEEN '" & agstrDateF & "' AND '" & agstrDateT & "'"
				'2009/01/26 add start by kita
				xOuenDate(KIHON,DATE_FROM)=agstrDateF
				xOuenDate(KIHON,DATE_TO)=agstrDateT
				'2009/01/26 add end   by kita
				if xIdx = 0 then
					'SP1～3範囲を除く
					for xIdx2 = 1 to 3
						if agTankaSet(2 + xIdx2,0) = 1 then
							
							'月度範囲が年跨ぎでない場合
							if mid(agstrDateF,1,4) = mid(agstrDateT,1,4) then
'' chg-sta 2006/06/08
								'特殊日付が年跨ぎの場合
								if agTimeDate(2 + xIdx2,0) > agTimeDate(2 + xIdx2,1) then
									xDateFr = mid(agstrNengetu,1,4) & "/" & agTimeDate(2 + xIdx2,0)
									xDateTo = CStr(CLng(mid(agstrNengetu,1,4)) + 1) & "/" & agTimeDate(2 + xIdx2,1)
								Else
									xDateFr = mid(agstrNengetu,1,4) & "/" & agTimeDate(2 + xIdx2,0)
									xDateTo = mid(agstrNengetu,1,4) & "/" & agTimeDate(2 + xIdx2,1)
								End If
'' chg-sta 2006/06/08
							'月度範囲が年跨ぎの場合
							else
								'特殊日付が年跨ぎの場合
								if agTimeDate(2 + xIdx2,0) > agTimeDate(2 + xIdx2,1) then
									xDateFr = mid(agstrDateF,1,4) & "/" & agTimeDate(2 + xIdx2,0)
									xDateTo = mid(agstrDateT,1,4) & "/" & agTimeDate(2 + xIdx2,1)
								'特殊日付が年跨ぎでない場合
								else
									'月度開始日(年を含まない) <= 特殊日付Fr
									if mid(agstrDateF,6,5) <= agTimeDate(2 + xIdx2,0) then
										xDateFr = mid(agstrDateF,1,4) & "/" & agTimeDate(2 + xIdx2,0)
										xDateTo = mid(agstrDateF,1,4) & "/" & agTimeDate(2 + xIdx2,1)
									else
										xDateFr = mid(agstrDateT,1,4) & "/" & agTimeDate(2 + xIdx2,0)
										xDateTo = mid(agstrDateT,1,4) & "/" & agTimeDate(2 + xIdx2,1)
									end if
								end if
							end if
							xSql = xSql & " AND NOT (B_勤怠F.年月日 BETWEEN '" & xDateFr & "' AND '" & xDateTo & "'"
							xSql = xSql & " or B_勤怠F.年月日 BETWEEN '" & dateadd("yyyy",-1,xDateFr) & "' AND '" & dateadd("yyyy",-1,xDateTo) & "')"
						end if
					next
				elseif agTankaSet(2 + xIdx,0) = 1 then
					'SP範囲
					
					'月度範囲が年跨ぎでない場合
					if mid(agstrDateF,1,4) = mid(agstrDateT,1,4) then
'' chg-sta 2006/06/08
						'特殊日付が年跨ぎの場合
						if agTimeDate(2 + xIdx,0) > agTimeDate(2 + xIdx,1) then
							xDateFr = mid(agstrNengetu,1,4) & "/" & agTimeDate(2 + xIdx,0)
							xDateTo = CStr(CLng(mid(agstrNengetu,1,4)) + 1) & "/" & agTimeDate(2 + xIdx,1)
						Else
							xDateFr = mid(agstrNengetu,1,4) & "/" & agTimeDate(2 + xIdx,0)
							xDateTo = mid(agstrNengetu,1,4) & "/" & agTimeDate(2 + xIdx,1)
						End If
'' chg-end 2006/06/08
					'月度範囲が年跨ぎの場合
					else
						'特殊日付が年跨ぎの場合
						if agTimeDate(2 + xIdx,0) > agTimeDate(2 + xIdx,1) then
							xDateFr = mid(agstrDateF,1,4) & "/" & agTimeDate(2 + xIdx,0)
							xDateTo = mid(agstrDateT,1,4) & "/" & agTimeDate(2 + xIdx,1)
						'特殊日付が年跨ぎでない場合
						else
							'月度開始日(年を含まない) <= 特殊日付Fr
							if mid(agstrDateF,6,5) <= agTimeDate(2 + xIdx,0) then
								xDateFr = mid(agstrDateF,1,4) & "/" & agTimeDate(2 + xIdx,0)
								xDateTo = mid(agstrDateF,1,4) & "/" & agTimeDate(2 + xIdx,1)
							else
								xDateFr = mid(agstrDateT,1,4) & "/" & agTimeDate(2 + xIdx,0)
								xDateTo = mid(agstrDateT,1,4) & "/" & agTimeDate(2 + xIdx,1)
							end if
						end if
					end if
					xSql = xSql & " AND (B_勤怠F.年月日 BETWEEN '" & xDateFr & "' AND '" & xDateTo & "'"
					xSql = xSql & " or B_勤怠F.年月日 BETWEEN '" & dateadd("yyyy",-1,xDateFr) & "' AND '" & dateadd("yyyy",-1,xDateTo) & "')"
					
					'2009/01/26 add start by kita
					xOuenDate(xIdx,DATE_FROM)=xDateFr
					xOuenDate(xIdx,DATE_TO)=xDateTo
					'2009/01/26 add end   by kita
				end if			
			
			else							'PA/A
				xSql = xSql & " AND B_勤怠F.年月日 BETWEEN '" & agstrDateFPA & "' AND '" & agstrDateTPA & "'"
				'2009/01/26 add start by kita
				xOuenDate(KIHON,DATE_FROM)=agstrDateFPA
				xOuenDate(KIHON,DATE_TO)=agstrDateTPA
				'2009/01/26 add end   by kita
				if xIdx = 0 then
					'SP1～3範囲を除く
					for xIdx2 = 1 to 3
						if agTankaSet(2 + xIdx2,0) = 1 then
							
							'月度範囲が年跨ぎでない場合
							if mid(agstrDateFPA,1,4) = mid(agstrDateTPA,1,4) then
'' chg-sta 2006/06/08
								'特殊日付が年跨ぎの場合
								if agTimeDate(2 + xIdx2,0) > agTimeDate(2 + xIdx2,1) then
									xDateFr = mid(agstrNengetu,1,4) & "/" & agTimeDate(2 + xIdx2,0)
									xDateTo = CStr(CLng(mid(agstrNengetu,1,4)) + 1) & "/" & agTimeDate(2 + xIdx2,1)
								Else
									xDateFr = mid(agstrNengetu,1,4) & "/" & agTimeDate(2 + xIdx2,0)
									xDateTo = mid(agstrNengetu,1,4) & "/" & agTimeDate(2 + xIdx2,1)
								End If
'' chg-end 2006/06/08
							'月度範囲が年跨ぎの場合
							else
								'特殊日付が年跨ぎの場合
								if agTimeDate(2 + xIdx2,0) > agTimeDate(2 + xIdx2,1) then
									xDateFr = mid(agstrDateFPA,1,4) & "/" & agTimeDate(2 + xIdx2,0)
									xDateTo = mid(agstrDateTPA,1,4) & "/" & agTimeDate(2 + xIdx2,1)
								'特殊日付が年跨ぎでない場合
								else
									'月度開始日(年を含まない) <= 特殊日付Fr
									if mid(agstrDateF,6,5) <= agTimeDate(2 + xIdx2,0) then
										xDateFr = mid(agstrDateFPA,1,4) & "/" & agTimeDate(2 + xIdx2,0)
										xDateTo = mid(agstrDateFPA,1,4) & "/" & agTimeDate(2 + xIdx2,1)
									else
										xDateFr = mid(agstrDateTPA,1,4) & "/" & agTimeDate(2 + xIdx2,0)
										xDateTo = mid(agstrDateTPA,1,4) & "/" & agTimeDate(2 + xIdx2,1)
									end if
								end if
							end if
							xSql = xSql & " AND NOT (B_勤怠F.年月日 BETWEEN '" & xDateFr & "' AND '" & xDateTo & "'"
							xSql = xSql & " or B_勤怠F.年月日 BETWEEN '" & dateadd("yyyy",-1,xDateFr) & "' AND '" & dateadd("yyyy",-1,xDateTo) & "')"
						end if
					next
				elseif agTankaSet(2 + xIdx,0) = 1 then
					'SP範囲
					
					'月度範囲が年跨ぎでない場合
					if mid(agstrDateFPA,1,4) = mid(agstrDateTPA,1,4) then
'' chg-sta 2006/06/08
						'特殊日付が年跨ぎの場合
						if agTimeDate(2 + xIdx,0) > agTimeDate(2 + xIdx,1) then
							xDateFr = mid(agstrNengetu,1,4) & "/" & agTimeDate(2 + xIdx,0)
							xDateTo = CStr(CLng(mid(agstrNengetu,1,4)) + 1) & "/" & agTimeDate(2 + xIdx,1)
						Else
							xDateFr = mid(agstrNengetu,1,4) & "/" & agTimeDate(2 + xIdx,0)
							xDateTo = mid(agstrNengetu,1,4) & "/" & agTimeDate(2 + xIdx,1)
						End If
'' chg-end 2006/06/08
					'月度範囲が年跨ぎの場合
					else
						'特殊日付が年跨ぎの場合
						if agTimeDate(2 + xIdx,0) > agTimeDate(2 + xIdx,1) then
							xDateFr = mid(agstrDateFPA,1,4) & "/" & agTimeDate(2 + xIdx,0)
							xDateTo = mid(agstrDateTPA,1,4) & "/" & agTimeDate(2 + xIdx,1)
						'特殊日付が年跨ぎでない場合
						else
							'月度開始日(年を含まない) <= 特殊日付Fr
							if mid(agstrDateFPA,6,5) <= agTimeDate(2 + xIdx,0) then
								xDateFr = mid(agstrDateFPA,1,4) & "/" & agTimeDate(2 + xIdx,0)
								xDateTo = mid(agstrDateFPA,1,4) & "/" & agTimeDate(2 + xIdx,1)
							else
								xDateFr = mid(agstrDateTPA,1,4) & "/" & agTimeDate(2 + xIdx,0)
								xDateTo = mid(agstrDateTPA,1,4) & "/" & agTimeDate(2 + xIdx,1)
							end if
						end if
					end if
					xSql = xSql & " AND (B_勤怠F.年月日 BETWEEN '" & xDateFr & "' AND '" & xDateTo & "'"
					xSql = xSql & " or B_勤怠F.年月日 BETWEEN '" & dateadd("yyyy",-1,xDateFr) & "' AND '" & dateadd("yyyy",-1,xDateTo) & "')"
					'2009/01/26 add start by kita
					xOuenDate(xIdx,DATE_FROM)=xDateFr
					xOuenDate(xIdx,DATE_TO)=xDateTo
					'2009/01/26 add end   by kita					
				end if
'2009/08/06 ﾊﾞｸﾞ修正(上に移動) by doi
'					'2009/01/26 add start by kita
'					xOuenDate(xIdx,DATE_FROM)=xDateFr
'					xOuenDate(xIdx,DATE_TO)=xDateTo
'					'2009/01/26 add end   by kita					
			end if
			
			xSql = xSql & " GROUP BY "
			xSql = xSql & " B_勤怠F.社員CD"
			xSql = xSql & ",M_社員.氏名"
			xSql = xSql & ",M_社員.社員区分"
			xSql = xSql & ",B_勤怠F.企業CD"
			if xIdx = 0 then
				'日・祝日設定がある場合
				if agTankaSet(2,0) = 1 then
					xSql = xSql & ",CASE WHEN M_祝祭日.年月日 IS NOT NULL THEN 2 ELSE"
					xSql = xSql & " CASE WHEN DATEPART(WEEKDAY, B_勤怠F.年月日) = 1 THEN 2 ELSE "
				else
					xSql = xSql & ",CASE WHEN M_祝祭日.年月日 IS NOT NULL THEN 0 ELSE"
					xSql = xSql & " CASE WHEN DATEPART(WEEKDAY, B_勤怠F.年月日) = 1 THEN 0 ELSE "
				end if
				'土曜設定がある場合
				if agTankaSet(1,0) = 1 then
					xSql = xSql & " CASE WHEN DATEPART(WEEKDAY, B_勤怠F.年月日) = 7 THEN 1 ELSE"
				else
					xSql = xSql & " CASE WHEN DATEPART(WEEKDAY, B_勤怠F.年月日) = 7 THEN 0 ELSE"
				end if
				xSql = xSql & " 0 END END END "
			end if
			If CInt(agintHyoujiSyozoku) = 0 Then
				' 現所属の場合
				xSql = xSql & ", M_社員.店舗CD "
			Else
				' 入力実績の場合
				xSql = xSql & ",B_勤怠F.店舗CD "
			End If
			xSql = xSql & ",M_社員.基本単価"
			xSql = xSql & ",M_社員.単価1,M_社員.単価2,M_社員.単価3,M_社員.単価4"
			xSql = xSql & ",M_社員.新単価開始日"
			xSql = xSql & ",M_社員.新基本単価"
			xSql = xSql & ",M_社員.新単価1,M_社員.新単価2,M_社員.新単価3,M_社員.新単価4"
'' ------------
			If CInt(agintHyoujiSyozoku) = 0 Then
				' 「現所属」が選択されてい場合
				xSql = xSql & ", M_社員.部署CD, M_部署.部署名称, M_社員.管理区分, M_管理区分.管理区分名称 "
			Else
				' 「実績入力」が選択されている場合
				xSql = xSql & ", B_勤怠F.部署CD, M_部署.部署名称, M_社員.管理区分, M_管理区分.管理区分名称 "
			End If
'' ------------
		
		end if
		
	next
	
	xSql = xSql & " ORDER BY"
	xSql = xSql & " B_勤怠F.社員CD,部署CD,適用区分"

'Response.Write xSql
'Response.End
	'SQL実行
	select case cfMkArraySearchData(xSql,agintWorkTbCnt,agWorkTb,false)
	case SQL_NG
	'エラー
		call csOutputLogTxt(err.number, "afoutWork3(crw.asp):" & err.Description & "【SQL】" & xSql, "Error","gbr040")
		exit function
	case SQL_DATA_NONE
	'該当データなし or 勤怠締されていない場合
		afoutWork3 = SQL_DATA_NONE
		exit function
	end select
	
    '---初期設定
	xJitudo = 0									'実働時間計
	xJinkenhi = 0								'人件費
	xJinkenhiRui = 0							'人件費累計
	xSyainCd = agWorkTb(W_COL_SYAIN_CD,0)		'社員コード
	xSyainNm = agWorkTb(W_COL_SYAIN_NM,0)		'社員名称
	xSyainKbn = agWorkTb(W_COL_SYAIN_KBN,0)		'社員区分
	xBusyoCd = agWorkTb(W_COL_BUSYO_CD,0)		'部署CD
	xBusyoNm = agWorkTb(W_COL_BUSYO_NM,0)		'部署名称
	xKanriKubunCd = agWorkTb(W_COL_KANRI_CD,0)	'管理区分CD
	xKanriKubunNm = agWorkTb(W_COL_KANRI_NM,0)	'管理区分名称
	xShukkinsu = 0                              '出勤数
	xYukyusu = 0                                '有給数
	xKekkinsu = 0                               '欠勤数
	
	Redim agWorkTb_S(5,W_COL_MAX - 1)			'社員用配列
	xInsCount = 0                               '出力ﾚｺｰﾄﾞ数 2009/01/14 add by kita
	
	for agWorkIdx = 0 to agintWorkTbCnt - 1 
		
		'◆社員コードブレイク◆
		if cstr(xSyainCd) <> cstr(agWorkTb(W_COL_SYAIN_CD,agWorkIdx)) or _
		   (cint(agintSort)>1 and cstr(xBusyoCd) <> cstr(agWorkTb(W_COL_BUSYO_CD,agWorkIdx))) then
			
			'人件費累計取得
			xJinkenhiRui = afGetJinkenhikei(agTenpTb(T_COL_TENP_CD,inIdx),xSyainCd,inSyainKbn,inSimeYm)
			if xJinkenhiRui = "" then
				exit function
			end if
			
			'If CLng(xJitudo) > 0 Then
			'実働時間ありor出勤・有給・欠勤日数がある
			If CLng(xJitudo) > 0 or _
				CLng(xShukkinsu)>0 or CLng(xYukyusu)>0 or CLng(xKekkinsu)>0 Then

				'実働時間が有る場合のみワーク作成
				if afInsWork(0,agTenpTb(T_COL_TENP_CD,inIdx),agTenpTb(T_COL_TENP_NM,inIdx), _
						xSyainCd,xSyainNm,xSyainKbn,xJitudo,xJinkenhi,xJinkenhiRui,xBusyoCd,xBusyoNm,xKanriKubunCd,xKanriKubunNm) = false then
					exit function
				end if
				xInsCount = clng(xInsCount) + 1  '出力ﾚｺｰﾄﾞ数 2009/01/14 add by kita
			End If
			
			'2009/01/14 add start by kita 応援ﾃﾞｰﾀ作成処理
			'①応援表示有りのとき
			if agintOuenHyoji = "1" then
					
				'**B_応援Fから対象ﾃﾞｰﾀを取得する**
				if afGetOuenData(agintKigyoCd,agTenpTb(T_COL_TENP_CD,inIdx),xSyainCd,xOuenDate(KIHON,DATE_FROM),xOuenDate(KIHON,DATE_TO),inSyainKbn, _ 
				     xOuenJitudo,xOuenTan1,xOuenTan2,xOuenTan3,xOuenTan4,xOuenJinkenhi,xOuenNisu) = true then
								
					'**応援人件費累計取得**
					xOuenJinkenhiRui = afGetJinkenhikeiOuen(agintKigyoCd,agTenpTb(T_COL_TENP_CD,inIdx),xSyainCd,mid(agstrNengetu,1,4),xOuenDate(KIHON,DATE_TO),1)
					if xOuenJinkenhiRui = "" then
						exit function
					end if
						
					'**応援ﾃﾞｰﾀﾜｰｸ作成及び実労働時間更新処理**
					if afInsWorkOuen(agTenpTb(T_COL_TENP_CD,inIdx),agTenpTb(T_COL_TENP_NM,inIdx), _
						xSyainCd,xSyainNm,xSyainKbn,xJitudo,xOuenJitudo,xOuenTan1,xOuenTan2,xOuenTan3,xOuenTan4,_
						xOuenNisu,xOuenJinkenhi,xOuenJinkenhiRui,agTenpTb(T_COL_TENP_CD,inIdx),agTenpTb(T_COL_TENP_NM,inIdx), _ 
						xBusyoCd,xBusyoNm,xKanriKubunCd,xKanriKubunNm,1,"B_勤怠F") = false then
						exit function
					end if
					xInsCount = xInsCount + 1
				
				end if
			end if
			'2009/01/14 add end   by kita
			
			xJitudo = 0											'実働時間計
			xJinkenhi = 0										'人件費
			xJinkenhiRui = 0									'人件費累計
			xSyainCd = agWorkTb(W_COL_SYAIN_CD,agWorkIdx)		'社員コード
			xSyainNm = agWorkTb(W_COL_SYAIN_NM,agWorkIdx)		'社員名称
			xSyainKbn = agWorkTb(W_COL_SYAIN_KBN,agWorkIdx)		'社員区分
			xBusyoCd = agWorkTb(W_COL_BUSYO_CD,agWorkIdx)		'部署CD
			xBusyoNm = agWorkTb(W_COL_BUSYO_NM,agWorkIdx)		'部署名称
			xKanriKubunCd = agWorkTb(W_COL_KANRI_CD,agWorkIdx)	'管理区分CD
			xKanriKubunNm = agWorkTb(W_COL_KANRI_NM,agWorkIdx)	'管理区分名称
			Redim agWorkTb_S(5,W_COL_MAX - 1)					'社員用配列
			'2009/01/14 add start by kita
			xOuenJitudo = 0                                     '実働時間計応援
			xOuenTan1 = 0                                       '単価1時間応援
			xOuenTan2 = 0                                       '単価2時間応援
			xOuenTan3 = 0                                       '単価3時間応援
			xOuenTan4 = 0                                       '単価4時間応援
			xOuenNisu = 0                                       '出勤日数応援
			xOuenJinkenhi = 0                                   '人件費応援
			xOuenJinkenhiRui = 0                                '人件費累計応援
			'2009/01/14 add end   by kita 
			xShukkinsu = 0                                      '出勤数
			xYukyusu = 0                                        '有給数
			xKekkinsu = 0                                       '欠勤数
			
		end if		
		
		'------------------------------[配列編集]------------------------------
		for xIdx = 0 to W_COL_MAX - 1
			if xIdx>=4 and xIdx<=14 then
				agWorkTb_S(cint(agWorkTb(W_COL_TEKIYO_KBN,agWorkIdx)),xIdx) = ccur(agWorkTb_S(cint(agWorkTb(W_COL_TEKIYO_KBN,agWorkIdx)),xIdx))+agWorkTb(xIdx,agWorkIdx)
			else
				agWorkTb_S(cint(agWorkTb(W_COL_TEKIYO_KBN,agWorkIdx)),xIdx) = agWorkTb(xIdx,agWorkIdx)
			end if
		next
		
		'------------------------------[集計処理]------------------------------
		xJitudo = xJitudo + ccur(agWorkTb(W_COL_JITUDO,agWorkIdx))
		xJinkenhi = xJinkenhi + ccur(agWorkTb(W_COL_JINKENHI,agWorkIdx))
		xJinkenhiRui = xJinkenhiRui + ccur(agWorkTb(W_COL_JINKENHIKEI,agWorkIdx))
		xShukkinsu = xShukkinsu + ccur(agWorkTb(W_COL_SYUKINSU,agWorkIdx))
		xYukyusu = xYukyusu + ccur(agWorkTb(W_COL_YUKYUSU,agWorkIdx))
		xKekkinsu = xKekkinsu + ccur(agWorkTb(W_COL_KEKKINSU,agWorkIdx))
		
		xBusyoCd = agWorkTb(W_COL_BUSYO_CD,agWorkIdx)		'部署CD
	next
	
	'◆終了処理◆
	
	'人件費累計取得
	xJinkenhiRui = afGetJinkenhikei(agTenpTb(T_COL_TENP_CD,inIdx),xSyainCd,inSyainKbn,inSimeYm)
	if xJinkenhiRui = "" then
		exit function
	end if
		
'	If CLng(xJitudo) > 0 Then
	'実働時間ありor出勤・有給・欠勤日数がある
	If CLng(xJitudo) > 0 or _
		CLng(xShukkinsu)>0 or CLng(xYukyusu)>0 or CLng(xKekkinsu)>0 Then
		'実働時間が有る場合のみワーク作成
		'ワーク作成
		if afInsWork(0,agTenpTb(T_COL_TENP_CD,inIdx),agTenpTb(T_COL_TENP_NM,inIdx), _
				xSyainCd,xSyainNm,xSyainKbn,xJitudo,xJinkenhi,xJinkenhiRui,xBusyoCd,xBusyoNm,xKanriKubunCd,xKanriKubunNm) = false then
			exit function
		end if
		xInsCount = clng(xInsCount) + 1 '出力ﾚｺｰﾄﾞ数 2009/01/14 add by kita
	'2009/01/14 dell start by kita
	'' add-sta 2007/02/27
	'Else
		'afoutWork3 = SQL_DATA_NONE
		'Exit Function
	'' add-end 2007/02/27
	'2009/01/14 dell end  by kita 	
	End If
	
	'2009/01/14 add start by kita 応援ﾃﾞｰﾀ作成処理
	'①応援表示有りのとき
	if agintOuenHyoji = "1" then
	
		'**B_応援Fから対象ﾃﾞｰﾀを取得する**
		if afGetOuenData(agintKigyoCd,agTenpTb(T_COL_TENP_CD,inIdx),xSyainCd,xOuenDate(KIHON,DATE_FROM),xOuenDate(KIHON,DATE_TO),inSyainKbn, _ 
		                 xOuenJitudo,xOuenTan1,xOuenTan2,xOuenTan3,xOuenTan4,xOuenJinkenhi,xOuenNisu) = true then
			
			'**応援人件費累計取得**
			xOuenJinkenhiRui = afGetJinkenhikeiOuen(agintKigyoCd,agTenpTb(T_COL_TENP_CD,inIdx),xSyainCd,mid(agstrNengetu,1,4),xOuenDate(KIHON,DATE_TO),1)
			if xOuenJinkenhiRui = "" then
				exit function
			end if

			'**応援ﾃﾞｰﾀﾜｰｸ作成及び実労働時間更新処理**
			if afInsWorkOuen(agTenpTb(T_COL_TENP_CD,inIdx),agTenpTb(T_COL_TENP_NM,inIdx), _
					xSyainCd,xSyainNm,xSyainKbn,xJitudo,xOuenJitudo,xOuenTan1,xOuenTan2,xOuenTan3,xOuenTan4,_
					xOuenNisu,xOuenJinkenhi,xOuenJinkenhiRui,agTenpTb(T_COL_TENP_CD,inIdx),agTenpTb(T_COL_TENP_NM,inIdx),_
					xBusyoCd,xBusyoNm,xKanriKubunCd,xKanriKubunNm,1,"B_勤怠F") = false then
				exit function
				xInsCount = clng(xInsCount) + 1
			end if                
		                 
		elseif clng(xInsCount) =< 0 Then
			afoutWork3 = SQL_DATA_NONE
			exit Function
		end if
	else
	'②応援表示無しのとき
		If clng(xInsCount) =< 0 Then
			afoutWork3 = SQL_DATA_NONE
			exit Function
		end if
	end if
	'2009/01/14 add end   by kita

	afoutWork3 = SQL_SUCCESS
	
end function

function afGetOuenData(xKigyoCd,xTempoCd,xSyainCd,xDateFr,xDateTo,inSyainKbn, _
					   xOuenJitudo,xOuenTan1,xOuenTan2,xOuenTan3,xOuenTan4,xOuenJinkenhi,xOuenNisu)
'************************************************************************
'*  関数名　　: afGetOuenData
'*  版数　　　: 001
'*  機能概要　: 応援ﾌｧｲﾙﾃﾞｰﾀ取得
'*  引数　　　: xKigyoCd:企業CD,xSyainCd:社員CD,xDateFr:開始日,xDateTo:終了日,inSyainKbn:社員区分
'*  戻り値　　: SQL_DATA_NONE･･･ﾃﾞｰﾀ無し,SQL_NG･･･ﾃﾞｰﾀﾍﾞｰｽｴﾗｰ,SQL_SUCCESS…成功
'*  備考　　　: 
'*  更新履歴　: 2009/01/14 Rev 9.1.13 新規作成  by 北原
'*  更新履歴　: 2010/07/07 Rev 10.07.07 応援表示不正是正  by 樋野
'************************************************************************
	Dim xSql
	Dim agintOuenCnt
	Dim agstrOuenTbl()
	
	afGetOuenData = false

	'**B_応援Fから他店に応援に行ったデータを抽出する**
	xSql = "SELECT "
	xSql = xSql & " SUM(ISNULL(B_応援F.実労働時間,0)) AS 実労働時間"
	xSql = xSql & ",SUM(ISNULL(B_応援F.単価1時間,0)) AS 単価1時間"
	xSql = xSql & ",SUM(ISNULL(B_応援F.単価2時間,0)) AS 単価2時間"
	xSql = xSql & ",SUM(ISNULL(B_応援F.単価3時間,0)) AS 単価3時間"
	xSql = xSql & ",SUM(ISNULL(B_応援F.単価4時間,0)) AS 単価4時間"
	xSql = xSql & ",SUM(ISNULL(B_応援F.人件費,0))"
	xSql = xSql & ",COUNT(DISTINCT B_応援F.年月日) AS 出勤日数 "
	xSql = xSql & "FROM B_応援F "
	xSql = xSql & " LEFT JOIN B_勤怠F ON"
	xSql = xSql & " B_応援F.企業CD = B_勤怠F.企業CD AND "
	xSql = xSql & " B_応援F.社員CD = B_勤怠F.社員CD AND "
	xSql = xSql & " B_応援F.年月日 = B_勤怠F.年月日 "
	
	xSql = xSql & "WHERE"
	xSql = xSql & " B_応援F.企業CD = " & xKigyoCd & " AND "
	xSql = xSql & " B_応援F.店舗CD <>  B_勤怠F.店舗CD AND "		'
 	xSql = xSql & " B_応援F.社員CD = " & xSyainCd & " AND ("	
	xSql = xSql & " B_応援F.年月日 BETWEEN '" & xDateFr & "' AND '" & xDateTo & "') "
	
	xSql = xSql & " AND B_応援F.実労働時間 > 0 "

	'SQL実行
	select case cfMkArraySearchData(xSql,agintOuenCnt,agstrOuenTbl,false)
	case SQL_NG
	'エラー
		call csOutputLogTxt(err.number, "afGetOuenData(crw.asp):" & err.Description & "【SQL】" & xSql, "Error","gbr040")
		exit function
	case SQL_DATA_NONE
	'該当データなし
		afGetOuenData = false
		exit function
	end select
	
	'取得値をｾｯﾄ
	if agstrOuenTbl(0,0) > 0 and agstrOuenTbl(6,0) > 0 then
	    xOuenJitudo = agstrOuenTbl(0,0)
		xOuenTan1 = agstrOuenTbl(1,0)
		xOuenTan2 = agstrOuenTbl(2,0)
		xOuenTan3 = agstrOuenTbl(3,0)
		xOuenTan4 = agstrOuenTbl(4,0)
		xOuenJinkenhi = agstrOuenTbl(5,0)
		xOuenNisu = agstrOuenTbl(6,0)
	else
		afGetOuenData = false
		exit function
	end if
	
	afGetOuenData = true
		
end function

function afGetJinkenhikeiOuen(inKigyoCd,inTempoCd,inSyainCd,inYear,inDateTo,inOuenKbn)
'************************************************************************
'*  関数名　　: afGetJinkenhikeiOuen
'*  版数　　　: 001
'*  機能概要　: 応援ﾌｧｲﾙﾃﾞｰﾀ人件費累計取得
'*  引数　　　: xKigyoCd:企業CD,xTempoCd:店舗CDxSyainCd:社員CD,inYear:年,xDateTo:終了日,inOuenKbn:応援区分
'*  戻り値　　: SQL_DATA_NONE･･･ﾃﾞｰﾀ無し,SQL_NG･･･ﾃﾞｰﾀﾍﾞｰｽｴﾗｰ,SQL_SUCCESS…成功
'*  備考　　　: 
'*  更新履歴　: 2009/01/14 Rev 9.1.13 新規作成  by 北原
'*  更新履歴　: 2010/07/07 Rev 10.07.07 応援表示不正是正  by 樋野
'************************************************************************
	Dim xSql
	Dim agintOuenCnt
	Dim agstrOuenTbl()
	
	afGetJinkenhikeiOuen = ""

	'**B_応援Fから他店に応援に行った人件費累計を取得する**
	xSql = "SELECT "
	xSql = xSql & "SUM(ISNULL(B_応援F.人件費,0))"
	xSql = xSql & "FROM B_応援F "
	xSql = xSql & " LEFT JOIN B_勤怠F ON"					 
	xSql = xSql & " B_応援F.企業CD = B_勤怠F.企業CD AND "	 
	xSql = xSql & " B_応援F.社員CD = B_勤怠F.社員CD AND "	 
	xSql = xSql & " B_応援F.年月日 = B_勤怠F.年月日 "		 
	xSql = xSql & "WHERE"
	xSql = xSql & " B_応援F.企業CD = " & inKigyoCd & " AND "
	if inOuenKbn = "1" then
   		xSql = xSql & " B_応援F.店舗CD <> B_勤怠F.店舗CD  AND "			 
	else
		xSql = xSql & " B_応援F.店舗CD = " & inTempoCd & " AND "
	end if
	xSql = xSql & " B_応援F.社員CD = " & inSyainCd & " AND ("
	xSql = xSql & " B_応援F.年月日 BETWEEN '" & inYear & "/01/01' AND '" & inDateTo & "') "

	'SQL実行
	select case cfMkArraySearchData(xSql,agintOuenCnt,agstrOuenTbl,false)
	case SQL_NG
	'エラー
		call csOutputLogTxt(err.number, "afGetJinkenhikeiOuen(crw.asp):" & err.Description & "【SQL】" & xSql, "Error","gbr040")
		exit function
	case SQL_DATA_NONE
	'該当データなし
		afGetJinkenhikeiOuen = 0
		exit function
	end select
	
	'取得値をｾｯﾄ
	afGetJinkenhikeiOuen = agstrOuenTbl(0,0)
		
end function

function afInsWorkOuen(inTenpCd,inTenpNm,inSyainCd,inSyainNm,inSyainKbn,inJitudo,inOuenJitudo, _
                       inOuenTan1,inOuenTan2,inOuenTan3,inOuenTan4,inOuenNisu,inJinkenhi,inJinkenhiRui,_
                       inOuenTempoCd,inOuenTempoNm,inBusyoCd,inBusyoNm,inKanriCd,inKanriNm,inOuenKbn,inTableNm)
'************************************************************************
'*  関数名　　: afInsWorkOuen
'*  版数　　　: 001
'*  機能概要　: ワーク挿入
'*  引数　　　: inTenpCd:店舗コード,inTenpNm:店舗名称,inSyainCd:社員コード,inSyainNm:社員名称,inSyainKbn:社員区分
'*      　　　: inJitudo:実労働時間,inOuenJitudo:応援実労働時間,inOuenTan1～inOuenTan4:単価1時間～単価4時間
'*      　　　: inOuenNisu:応援日数,inJinkenhi:人件費,inJinkenhiRui:人件費累計
'*      　　　: inOuenTempoCd:応援元店舗,inOuenTempoNm:応援元店舗名称,inBusyoCd:部署CD,inBusyoNm:部署名称
'*      　　　: inKanriCd:管理区分CD,inKanriNm:管理区分名称
'*      　　　: inOuenKbn:応援区分 1;応援出 2;応援入,inTableNm:勤怠ﾃﾞｰﾀ取得ﾃｰﾌﾞﾙ名
'*  戻り値　　: True:成功,False:失敗
'*  備考　　　:
'*  更新履歴　: 2009/01/14 Rev 9.1.13 新規作成  by 北原
'************************************************************************
	Dim xSql
	Dim xWhere
	Dim xCnt
	Dim xHizuke
	on error resume next
	
	afInsWorkOuen = false
	xCnt = 0
	
	'**出力行No取得**(応援出ﾃﾞｰﾀは出力行No=ﾚｺｰﾄﾞ数+1,応援入ﾃﾞｰﾀは出力行No=0)
	if inOuenKbn = "1" then
		xSql = "SELECT ISNULL(MAX([出力行№]),9999) "
		xSql = xSql & "FROM SVB_勤怠集計表_従業員 "
		xWhere = "WHERE "
		xWhere = xWhere & " [SESSIONID] = '" & agstrSessionID & "' AND "
		xWhere = xWhere & " [作成日時]  = '" & agstrDateTime & "' AND "
		xWhere = xWhere & " [企業CD]    = " & agintKigyoCd & " AND "
		xWhere = xWhere & " [店舗CD]    = " & inTenpCd & " AND "
		xWhere = xWhere & " [部署CD]    = " & inBusyoCd & " AND "
		xWhere = xWhere & " [社員CD]    = " & inSyainCd 
	
		'SQL実行
		select case cfGetSearchData(xSql & xWhere ,xCnt,false)
		case SQL_SUCCESS
			if xCnt = "9999" then
				xCnt = "0"
			else
				xCnt = cint(xCnt) + 1
			end if
		case SQL_NG
		'エラー
			call csOutputLogTxt(err.number, "afInsWorkOuen(crw.asp):" & err.Description & "【SQL】" & xSql, "Error","gbr040")
			exit function
		end select
	
	end if
	
	'**月度／日付範囲の表示内容**
	if agintHizukePhase = 0 then
		xHizuke = "" & left(agstrNengetu,4) & "年" & mid(agstrNengetu,6,2) & "月度"
	else
		xHizuke = "" & left(agstrHizuke_Start,4) & "年" & mid(agstrHizuke_Start,6,2) & "月" & _
					mid(agstrHizuke_Start,9,2) & "日(" & weekdayname(weekday(agstrHizuke_Start),true) & ") ～ " & _
					left(agstrHizuke_End,4) & "年" & mid(agstrHizuke_End,6,2) & "月" & _
					mid(agstrHizuke_End,9,2) & "日(" & weekdayname(weekday(agstrHizuke_End),true) & ")" 
	end if
	
	'**応援ﾃﾞｰﾀINSERT**			
	xSql = "INSERT INTO [SVB_勤怠集計表_従業員]("
	xSql = xSql & "[SESSIONID], [作成日時],"
	xSql = xSql & "[企業CD], "'[企業名称], "
	xSql = xSql & "[店舗CD], [店舗名称], "
	xSql = xSql & "[部署CD], [部署名称], "
	xSql = xSql & "[月度], "
	xSql = xSql & "[社員CD], [氏名], "
	xSql = xSql & "[社員区分], [社員区分名], "
	xSql = xSql & "[管理区分], [管理区分名称], "
	xSql = xSql & "[適用区分], [適用区分名], "
	xSql = xSql & "[出力行№], "
	xSql = xSql & "[単価1], [単価2], [単価3], [単価4], "
	xSql = xSql & "[早出時間], [残業時間], [深夜時間], [深夜残業時間], "
	xSql = xSql & "[有休日数], [欠勤日数], "
	'xSql = xSql & "[ﾛｸﾞｲﾝ企業CD], [ﾛｸﾞｲﾝ企業名称], "
	xSql = xSql & "[応援区分], "
	xSql = xSql & "[実労働時間応援], "
	xSql = xSql & "[単価1時間応援], [単価2時間応援], [単価3時間応援], [単価4時間応援], "
	xSql = xSql & "[出勤日数応援], "
	xSql = xSql & "[人件費応援], [人件費累計応援], "
	xSql = xSql & "[所属店舗CD], [所属店舗名称] "
	xSql = xSql & ") VALUES ("			
	xSql = xSql & "'" & agstrSessionID & "','" & agstrDateTime & "',"
	xSql = xSql & agintKigyoCd & ","
	'xSql = xSql & "'" & agTenpTb(0,T_COL_KIGYO_NM) & "',"
	xSql = xSql & inTenpCd & ","
	xSql = xSql & "'" & inTenpNm & "',"
	xSql = xSql & inBusyoCd & ",'" & inBusyoNm & "',"
	xSql = xSql & "'" & xHizuke & "',"
	xSql = xSql & inSyainCd & ","
	xSql = xSql & "'" & inSyainNm & "',"
	'社員区分
	if inSyainKbn <> "" then
		xSql = xSql & inSyainKbn & ","
	else
		xSql = xSql & "null,"
	end if
	xSql = xSql & "'" & afgetSyaKbnNm(inSyainKbn) & "',"
	'管理区分
	xSql = xSql & inKanriCd & ",'" & inKanriNm & "',"
	'適用区分
	xSql = xSql & "6,"
	xSql = xSql & "'" & afgetTekiyoNm(6) & "',"
	'出力行№
	xSql = xSql & xCnt & ","
	'単価1～欠勤日数
	xSql = xSql & "null,null,null,null,null,null,null,null,null,null,"
	'ﾛｸﾞｲﾝ企業CD, ﾛｸﾞｲﾝ企業名称
	'xSql = xSql & Session("wk_ComCD") & ", '" & Session("wk_ComName") & "',"
	'応援区分
	xSql = xSql & inOuenKbn & ","
	'実働時間応援
	if inOuenKbn = "1" then
		xSql = xSql & inJitudo & ","
	else
		xSql = xSql & inOuenJitudo & ","
	end if
	'単価時間1～4応援
	if inOuenKbn = "1" then
		if cint(inOuenTan1) > 0 or agTankaSet(0,0) = 1 then
			xSql = xSql & inOuenTan1 & ","
		else
			xSql = xSql & "null,"
		end if
		if cint(inOuenTan2) > 0 or agTankaSet(0,1) = 1 then
			xSql = xSql & inOuenTan2 & ","
		else
			xSql = xSql & "null,"
		end if
		if cint(inOuenTan3) > 0 or agTankaSet(0,2) = 1 then
			xSql = xSql & inOuenTan3 & ","
		else
			xSql = xSql & "null,"
		end if
		if cint(inOuenTan4) > 0 or agTankaSet(0,3) = 1 then
			xSql = xSql & inOuenTan4 & ","
		else
			xSql = xSql & "null,"
		end if
	else
		xSql = xSql & inOuenTan1 & "," & inOuenTan2 & "," & inOuenTan3 & "," & inOuenTan4 & ","
	end if
	'出勤日数応援
	xSql = xSql & inOuenNisu & ","
	'人件費応援
	xSql = xSql & inJinkenhi & ","
	'人件費累計応援
	xSql = xSql & inJinkenhiRui & ","
	'所属店舗CD
	xSql = xSql & inOuenTempoCd & ",'"
	'所属店舗名称
	xSql = xSql & inOuenTempoNm & "' "
	xSql = xSql & ")"

	objConn.execute xSql,xCnt
				
	'エラー
	if err<>0 then
		call csOutputLogTxt(err.number, "afInsWorkOuen(crw.asp):" & err.Description & "【SQL】" & xSql, "Error","gbr040")
		exit Function
	end if
	
	'**応援出ﾃﾞｰﾀの時、基本～SP3ﾜｰｸ更新処理**
	if inOuenKbn = "1" then
		if afUpdWorkOuen(inTenpCd,inBusyoCd,inSyainCd,inJitudo,inOuenJitudo, _
						 inOuenTan1,inOuenTan2,inOuenTan3,inOuenTan4, _
						 inOuenNisu,inJinkenhi,inJinkenhiRui,inTableNm) = false then
			exit function
		end if                
	end if

	afInsWorkOuen = True
	
end function

function afUpdWorkOuen(inTenpCd,inBusyoCd,inSyainCd,inJitudo,inOuenJitudo, _
					   inOuenTan1,inOuenTan2,inOuenTan3,inOuenTan4,_
					   inOuenNisu,inJinkenhi,inJinkenhiRui,inTableNm)
'************************************************************************
'*  関数名　　: afUpdWorkOuen
'*  版数　　　: 001
'*  機能概要　: ワーク更新
'*  引数　　　: inTenpCd:店舗コード,inBusyoCd:部署CD,inSyainCd:社員コード
'*      　　　: inJitudo:実労働時間,inOuenJitudo:応援実労働時間
'*      　　　: inOuenTan1～inOuenTan4:単価1時間～単価4時間,inOuenNisu:応援日数
'*      　　　: inJinkenhi:人件費,inJinkenhiRui:人件費累計,inTableNm:勤怠ﾃﾞｰﾀ取得ﾃｰﾌﾞﾙ名
'*  戻り値　　: True:成功,False:失敗
'*  備考　　　:
'*  更新履歴　: 2009/01/26 Rev 9.1.13 新規作成  by 北原
'*  更新履歴　: 2009/05/08 Rev 9.5.8 丸一日応援(他店からの応援)に行ったデータがある場合エラーとなる不具合修正 by M.Iiduka
'*  更新履歴　: 2009/07/07 Rev 9.7.7 応援有時の労働時間及び人件費のﾊﾞｸﾞ修正  by 北原
'************************************************************************
	Dim xSql
	Dim xSql1
	Dim xCnt
	Dim agintCnt       '応援以外の勤怠のﾚｺｰﾄﾞ数
	Dim agstrTbl()     '応援以外の勤怠のﾚｺｰﾄﾞ
	Dim agintOuenCnt   '各勤怠に該当する応援ﾃﾞｰﾀ数
	Dim agstrOuenTbl() '各勤怠に該当する応援ﾃﾞｰﾀ
	Dim xIndex
	Dim xSPIndex
	Dim xUpdFlg
	Dim xDelFlg
	Dim xOuenJitudo
	Dim xSatFlg        '出勤日数更新の為のﾌﾗｸﾞ(土曜)
	Dim xSunFlg        '出勤日数更新の為のﾌﾗｸﾞ(日祝) 
	Dim xSp1Flg        '出勤日数更新の為のﾌﾗｸﾞ(SP1) 
	Dim xSp2Flg        '出勤日数更新の為のﾌﾗｸﾞ(SP2) 
	Dim xSp3Flg        '出勤日数更新の為のﾌﾗｸﾞ(SP3) 
	on error resume next
	
	afUpdWorkOuen = false
	xDelFlg = false
		
	'**①出力されたSVB_勤怠集計表_従業員ﾃﾞｰﾀを取得**
	xSql = "SELECT  [適用区分],[実労働時間],[単価1時間],[単価2時間],[単価3時間],[単価4時間],[人件費],[人件費累計], "
	xSql = xSql & " (ISNULL([単価1時間],0) + ISNULL([単価2時間],0) + ISNULL([単価3時間],0) + ISNULL([単価4時間],0)) AS 単価時間集計, "
	xSql = xSql & " [出勤日数],ISNULL([有休日数],0),ISNULL([欠勤日数],0) "
	xSql = xSql & " FROM SVB_勤怠集計表_従業員 "
	xSql = xSql & " WHERE "
	xSql = xSql & " [SESSIONID] = '" & agstrSessionID & "' AND "
	xSql = xSql & " [作成日時]  = '" & agstrDateTime & "' AND "
	xSql = xSql & " [企業CD]    = " & agintKigyoCd & " AND "
	xSql = xSql & " [店舗CD]    = " & inTenpCd & " AND "
	xSql = xSql & " [部署CD]    = " & inBusyoCd & " AND "
	xSql = xSql & " [社員CD]    = " & inSyainCd & " AND "
	xSql = xSql & " [適用区分]  <> 6 "
	xSql = xSql & " ORDER BY [適用区分] DESC "
	
	'SQL実行
	select case cfMkArraySearchData(xSql,agintCnt,agstrTbl,false)
	case SQL_SUCCESS
	case SQL_DATA_NONE
		afUpdWorkOuen = True
		exit function
	case SQL_NG
	'エラー
		call csOutputLogTxt(err.number, "afUpdWorkOuen(crw.asp):" & err.Description & "【SQL】" & xSql, "Error","gbr040")
		exit function
	end select
	
	'**②B_応援Fから基本～SP3に該当する集計データを抽出する**
	for xIndex = 0 to agintCnt-1
	    
	    xUpdFlg = false
	    if agstrTbl(0,xIndex) <> "0" then
			xSql = "SELECT "
			xSql = xSql & " ISNULL(SUM(B_応援F.実労働時間),0) AS 実労働時間"
			xSql = xSql & ",ISNULL(SUM(B_応援F.単価1時間),0) AS 単価1時間"
			xSql = xSql & ",ISNULL(SUM(B_応援F.単価2時間),0) AS 単価2時間"
			xSql = xSql & ",ISNULL(SUM(B_応援F.単価3時間),0) AS 単価3時間"
			xSql = xSql & ",ISNULL(SUM(B_応援F.単価4時間),0) AS 単価4時間"
			xSql = xSql & ",ISNULL(SUM(B_応援F.人件費),0)"
			xSql = xSql & " FROM B_応援F "
			xSql = xSql & " LEFT JOIN M_祝祭日 ON"
			xSql = xSql & " M_祝祭日.年月日 = B_応援F.年月日 "
			xSql = xSql &"  WHERE"
			xSql = xSql & " B_応援F.企業CD = " & agintKigyoCd & " AND "
			xSql = xSql & " B_応援F.店舗CD <> " & inTenpCd & " AND "
			xSql = xSql & " B_応援F.社員CD = " & inSyainCd & " AND "
			xSql = xSql & " ( B_応援F.年月日 BETWEEN '" & xOuenDate(KIHON,DATE_FROM) & "' AND '" & xOuenDate(KIHON,DATE_TO) & "') AND "
			xSql = xSql & " B_応援F.実労働時間 > 0 "
	    
			select case agstrTbl(0,xIndex)			
			case "1"
				xSql = xSql & " AND DATEPART(WEEKDAY, B_応援F.年月日) = 7 "
				for xSPIndex = 1 to 3 
					if xOuenDate(xSPIndex,DATE_FROM) <> "" then
						xSql = xSql & " AND (B_応援F.年月日 NOT BETWEEN '" & xOuenDate(xSPIndex,DATE_FROM) & "' AND '" & xOuenDate(xSPIndex,DATE_TO) & "') "
					end if
				next
			case "2"
				xSql = xSql & " AND (M_祝祭日.年月日 IS NOT NULL "
				xSql = xSql & " OR DATEPART(WEEKDAY, B_応援F.年月日) = 1 )"
				for xSPIndex = 1 to 3 
					if xOuenDate(xSPIndex,DATE_FROM) <> "" then
						xSql = xSql & " AND (B_応援F.年月日 NOT BETWEEN '" & xOuenDate(xSPIndex,DATE_FROM) & "' AND '" & xOuenDate(xSPIndex,DATE_TO) & "') "
					end if
				next
			case "3"
				xSql = xSql & " AND ( B_応援F.年月日 BETWEEN '" & xOuenDate(SP1,DATE_FROM) & "' AND '" & xOuenDate(SP1,DATE_TO) & "') "
			case "4"
				xSql = xSql & " AND ( B_応援F.年月日 BETWEEN '" & xOuenDate(SP2,DATE_FROM) & "' AND '" & xOuenDate(SP2,DATE_TO) & "') "
			case "5"
				xSql = xSql & " AND ( B_応援F.年月日 BETWEEN '" & xOuenDate(SP3,DATE_FROM) & "' AND '" & xOuenDate(SP3,DATE_TO) & "') "
			end select
		
			'SQL実行
			select case cfMkArraySearchData(xSql,agintOuenCnt,agstrOuenTbl,false)
			case SQL_SUCCESS
			    if agstrOuenTbl(0,0) <> "" then
					inOuenTan1 = ccur(inOuenTan1)-ccur(agstrOuenTbl(1,0))
					inOuenTan2 = ccur(inOuenTan2)-ccur(agstrOuenTbl(2,0))
					inOuenTan3 = ccur(inOuenTan3)-ccur(agstrOuenTbl(3,0))
					inOuenTan4 = ccur(inOuenTan4)-ccur(agstrOuenTbl(4,0))
					xUpdFlg = true
				end if
			case SQL_NG
			'エラー
				call csOutputLogTxt(err.number, "afUpdWorkOuen(crw.asp):" & err.Description & "【SQL】" & xSql, "Error","gbr040")
				exit function
			end select
		else
			xUpdFlg = true
		end if
		
		if xUpdFlg = true then
		    select case agstrTbl(0,xIndex)
		    case "0"
		        '**③-1該当適用区分の実労働時間>0,もしくは有休>0,もしくは欠勤>0のとき更新処理
		    	if ccur(agstrTbl(8,xIndex)) > 0 or cint(agstrTbl(10,xIndex)) > 0 or cint(agstrTbl(11,xIndex)) > 0 then
		    	'if ccur(agstrTbl(8,xIndex))-ccur(xOuenJitudo) >= 0 or cint(agstrTbl(10,xIndex)) >= 0 or cint(agstrTbl(11,xIndex)) >= 0 then
					xSql = "UPDATE [SVB_勤怠集計表_従業員] SET "
					if agstrTbl(2,xIndex) <> "" then
						xSql = xSql & "[単価1時間] =" & (ccur(agstrTbl(2,xIndex))-ccur(inOuenTan1))
					end if
					if agstrTbl(3,xIndex) <> "" then
						xSql = xSql & ",[単価2時間] =" & (ccur(agstrTbl(3,xIndex))-ccur(inOuenTan2))
					end if
					if agstrTbl(4,xIndex) <> "" then
						xSql = xSql & ",[単価3時間] =" & (ccur(agstrTbl(4,xIndex))-ccur(inOuenTan3)) 
					end if
					if agstrTbl(5,xIndex) <> "" then
						xSql = xSql & ",[単価4時間] =" & (ccur(agstrTbl(5,xIndex))-ccur(inOuenTan4)) 
					end if
					xSql = xSql & " WHERE "
					xSql = xSql & " [SESSIONID] = '" & agstrSessionID & "' AND "
					xSql = xSql & " [作成日時]  = '" & agstrDateTime & "' AND "
					xSql = xSql & " [企業CD]    = " & agintKigyoCd & " AND "
					xSql = xSql & " [店舗CD]    = " & inTenpCd & " AND "
					xSql = xSql & " [部署CD]    = " & inBusyoCd & " AND "
					xSql = xSql & " [社員CD]    = " & inSyainCd & " AND "
					xSql = xSql & " [適用区分]  = " & agstrTbl(0,xIndex)						
				else
				'**③-2該当項目がない場合は削除**
				    'xSql = xSql & " DELETE [SVB_勤怠集計表_従業員] "
					'xSql = xSql & " WHERE "
					'xSql = xSql & " [SESSIONID] = '" & agstrSessionID & "' AND "
					'xSql = xSql & " [作成日時]  = '" & agstrDateTime & "' AND "
					'xSql = xSql & " [企業CD]    = " & agintKigyoCd & " AND "
					'xSql = xSql & " [店舗CD]    = " & inTenpCd & " AND "
					'xSql = xSql & " [部署CD]    = " & inBusyoCd & " AND "
					'xSql = xSql & " [社員CD]    = " & inSyainCd & " AND "
					'xSql = xSql & " [適用区分]  = " & agstrTbl(0,xIndex)
					'xDelFlg = true
				end if
							
			case else
				'**③-1該当適用区分の実労働時間>0もしくは有休>0,もしくは欠勤>0のとき更新処理
				if ccur(agstrTbl(8,xIndex)) > 0 or cint(agstrTbl(10,xIndex)) > 0 or cint(agstrTbl(11,xIndex)) > 0 then
				'if ccur(agstrTbl(8,xIndex))-ccur(agstrOuenTbl(0,0)) >= 0 or cint(agstrTbl(10,xIndex)) >= 0 or cint(agstrTbl(11,xIndex)) >= 0 then
					xSql = "UPDATE [SVB_勤怠集計表_従業員] SET "				
					if agstrTbl(2,xIndex) <> "" then
						xSql = xSql & "[単価1時間] =" & (ccur(agstrTbl(2,xIndex))-ccur(agstrOuenTbl(1,0))) 
					end if
					if agstrTbl(3,xIndex) <> "" then
						xSql = xSql & ",[単価2時間] =" & (ccur(agstrTbl(3,xIndex))-ccur(agstrOuenTbl(2,0))) 
					end if
					if agstrTbl(4,xIndex) <> "" then
						xSql = xSql & ",[単価3時間] =" & (ccur(agstrTbl(4,xIndex))-ccur(agstrOuenTbl(3,0))) 
					end if
					if agstrTbl(5,xIndex) <> "" then
						xSql = xSql & ",[単価4時間] =" & (ccur(agstrTbl(5,xIndex))-ccur(agstrOuenTbl(4,0))) 
					end if
					xSql = xSql & "WHERE "
					xSql = xSql & "[SESSIONID] = '" & agstrSessionID & "' AND "
					xSql = xSql & "[作成日時]  = '" & agstrDateTime & "' AND "
					xSql = xSql & "[企業CD]    = " & agintKigyoCd & " AND "
					xSql = xSql & "[店舗CD]    = " & inTenpCd & " AND "
					xSql = xSql & "[部署CD]    = " & inBusyoCd & " AND "
					xSql = xSql & "[社員CD]    = " & inSyainCd & " AND "
					xSql = xSql & "[適用区分]  = " & agstrTbl(0,xIndex)
				else
				'**③-2該当項目がない場合は削除**
				    'xSql = xSql & "DELETE [SVB_勤怠集計表_従業員] "
					'xSql = xSql & "WHERE "
					'xSql = xSql & "[SESSIONID] = '" & agstrSessionID & "' AND "
					'xSql = xSql & "[作成日時]  = '" & agstrDateTime & "' AND "
					'xSql = xSql & "[企業CD]    = " & agintKigyoCd & " AND "
					'xSql = xSql & "[店舗CD]    = " & inTenpCd & " AND "
					'xSql = xSql & "[部署CD]    = " & inBusyoCd & " AND "
					'xSql = xSql & "[社員CD]    = " & inSyainCd & " AND "
					'xSql = xSql & "[適用区分]  = " & agstrTbl(0,xIndex)
					'xDelFlg = true
				end if
			end select
	
			objConn.execute xSql,xCnt
							
			'エラー
			if err<>0 then
				call csOutputLogTxt(err.number, "afUpdWorkOuen(crw.asp):" & err.Description & "【SQL】" & xSql, "Error","gbr040")
				exit Function
			end if

		end if
		
	next
	
	'**④実労働時間,人件費,人件費累計の更新**
	xSql1 = "UPDATE [SVB_勤怠集計表_従業員] SET "
	xSql1= xSql1 & "[実労働時間] =" & (ccur(inJitudo)-ccur(inOuenJitudo)) 
	if agstrTbl(6,0) <> "" then
		xSql1 = xSql1 & ",[人件費] =" & (ccur(agstrTbl(6,0))-ccur(inJinkenhi)) 
	end if
	if agstrTbl(7,0) <> "" then
		xSql1 = xSql1 & ",[人件費累計] =" & (ccur(agstrTbl(7,0))-ccur(inJinkenhiRui)) 
	end if
	xSql1 = xSql1 & " WHERE "
	xSql1 = xSql1 & " [SESSIONID] = '" & agstrSessionID & "' AND "
	xSql1 = xSql1 & " [作成日時]  = '" & agstrDateTime & "' AND "
	xSql1 = xSql1 & " [企業CD]    = " & agintKigyoCd & " AND "
	xSql1 = xSql1 & " [店舗CD]    = " & inTenpCd & " AND "
	xSql1 = xSql1 & " [部署CD]    = " & inBusyoCd & " AND "
	xSql1 = xSql1 & " [社員CD]    = " & inSyainCd
	
	objConn.execute xSql1,xCnt
							
	'エラー
	if err<>0 then
		call csOutputLogTxt(err.number, "afUpdWorkOuen(crw.asp):" & err.Description & "【SQL】" & xSql, "Error","gbr040")
		exit Function
	end if
	
	
	'**⑤削除が実行された場合、出力行NOを更新**
	if xDelFlg = true then
		
		xSql = "UPDATE  [SVB_勤怠集計表_従業員] SET "
		xSql = xSql & " [出力行№] = 0 "
		xSql = xSql & " WHERE [出力行№] = "
		xSql = xSql & " (SELECT MIN([出力行№]) "
		xSql = xSql & " FROM [SVB_勤怠集計表_従業員] "
		xSql = xSql & " WHERE "
		xSql = xSql & " [SESSIONID] = '" & agstrSessionID & "' AND "
		xSql = xSql & " [作成日時]  = '" & agstrDateTime & "' AND "
		xSql = xSql & " [企業CD]    = " & agintKigyoCd & " AND "
		xSql = xSql & " [店舗CD]    = " & inTenpCd & " AND "
		xSql = xSql & " [部署CD]    = " & inBusyoCd & " AND "
		xSql = xSql & " [社員CD]    = " & inSyainCd & ") AND "
		xSql = xSql & " [SESSIONID] = '" & agstrSessionID & "' AND "
		xSql = xSql & " [作成日時]  = '" & agstrDateTime & "' AND "
		xSql = xSql & " [企業CD]    = " & agintKigyoCd & " AND "
		xSql = xSql & " [店舗CD]    = " & inTenpCd & " AND "
		xSql = xSql & " [部署CD]    = " & inBusyoCd & " AND "
		xSql = xSql & " [社員CD]    = " & inSyainCd
		
		objConn.execute xSql,xCnt
							
		'エラー
		if err<>0 then
			call csOutputLogTxt(err.number, "afUpdWorkOuen(crw.asp):" & err.Description & "【SQL】" & xSql, "Error","gbr040")
			exit Function
		end if
	end if
		
	if inTableNm = "B_勤怠F" then
		for xIndex = 0 to agintCnt-1
			
			'**⑥B_応援Fから基本～SP3に該当するデータを抽出する**
			xUpdFlg = false
			xSql = "SELECT SUM(更新.出勤日数)"
			xSql = xSql & " FROM ( "
			xSql = xSql & " SELECT"
			xSql = xSql & " B_応援F.年月日 AS 年月日"
			xSql = xSql & ",CASE WHEN  SUM(B_応援F.実労働時間) = B_勤怠F.実労働時間 THEN -1 ELSE 0 END AS 出勤日数"
			xSql = xSql & " FROM B_応援F "
			xSql = xSql & " LEFT JOIN M_祝祭日 ON"
			xSql = xSql & " M_祝祭日.年月日 = B_応援F.年月日 "
			xSql = xSql & " LEFT JOIN B_勤怠F ON"
			xSql = xSql & " B_応援F.企業CD = B_勤怠F.企業CD AND "
			xSql = xSql & " B_勤怠F.店舗CD = " & inTenpCd & "AND "
			xSql = xSql & " B_勤怠F.部署CD = " & inBusyoCd & "AND "
			xSql = xSql & " B_応援F.社員CD = B_勤怠F.社員CD AND "
			xSql = xSql & " B_応援F.年月日 = B_勤怠F.年月日 "
			xSql = xSql &"  WHERE"
			xSql = xSql & " B_応援F.企業CD = " & agintKigyoCd & " AND "
			xSql = xSql & " B_応援F.店舗CD <> " & inTenpCd & " AND "
			xSql = xSql & " B_応援F.社員CD = " & inSyainCd & " AND "
			xSql = xSql & " ( B_応援F.年月日 BETWEEN '" & xOuenDate(KIHON,DATE_FROM) & "' AND '" & xOuenDate(KIHON,DATE_TO) & "') AND "
			xSql = xSql & " B_応援F.実労働時間 > 0 "
		    
			select case agstrTbl(0,xIndex)
			case "0"
				if xSatFlg = true then
				xSql = xSql & " AND DATEPART(WEEKDAY, B_応援F.年月日) <> 7 "
				end If
				if xSunFlg = true then
				xSql = xSql & " AND (M_祝祭日.年月日 IS NULL "
				xSql = xSql & " AND DATEPART(WEEKDAY, B_応援F.年月日) <> 1 )"
				end if
				if xSp1Flg = true then
					xSql = xSql & " AND (B_応援F.年月日 NOT BETWEEN '" & xOuenDate(1,DATE_FROM) & "' AND '" & xOuenDate(1,DATE_TO) & "') "
				end if
				if xSp2Flg = true then
					xSql = xSql & " AND (B_応援F.年月日 NOT BETWEEN '" & xOuenDate(2,DATE_FROM) & "' AND '" & xOuenDate(2,DATE_TO) & "') "
				end if
				if xSp3Flg = true then
					xSql = xSql & " AND (B_応援F.年月日 NOT BETWEEN '" & xOuenDate(3,DATE_FROM) & "' AND '" & xOuenDate(3,DATE_TO) & "') "
				end if
			case "1"
				xSql = xSql & " AND DATEPART(WEEKDAY, B_応援F.年月日) = 7 "
				for xSPIndex = 1 to 3 
					if xOuenDate(xSPIndex,DATE_FROM) <> "" then
						xSql = xSql & " AND (B_応援F.年月日 NOT BETWEEN '" & xOuenDate(xSPIndex,DATE_FROM) & "' AND '" & xOuenDate(xSPIndex,DATE_TO) & "') "
					end if
				next
				xSatFlg = true
			case "2"
				xSql = xSql & " AND (M_祝祭日.年月日 IS NOT NULL "
				xSql = xSql & " OR DATEPART(WEEKDAY, B_応援F.年月日) = 1 )"
				for xSPIndex = 1 to 3 
					if xOuenDate(xSPIndex,DATE_FROM) <> "" then
						xSql = xSql & " AND (B_応援F.年月日 NOT BETWEEN '" & xOuenDate(xSPIndex,DATE_FROM) & "' AND '" & xOuenDate(xSPIndex,DATE_TO) & "') "
					end if
				next
				xSunFlg = true
			case "3"
				xSql = xSql & " AND ( B_応援F.年月日 BETWEEN '" & xOuenDate(SP1,DATE_FROM) & "' AND '" & xOuenDate(SP1,DATE_TO) & "') "
				xSp1Flg = true
			case "4"
				xSql = xSql & " AND ( B_応援F.年月日 BETWEEN '" & xOuenDate(SP2,DATE_FROM) & "' AND '" & xOuenDate(SP2,DATE_TO) & "') "
				xSp2Flg = true
			case "5"
				xSql = xSql & " AND ( B_応援F.年月日 BETWEEN '" & xOuenDate(SP3,DATE_FROM) & "' AND '" & xOuenDate(SP3,DATE_TO) & "') "
				xSp3Flg = true	
			end select
			
			xSql = xSql & " GROUP BY B_応援F.年月日,B_勤怠F.実労働時間) 更新"
			
			'SQL実行
			select case cfMkArraySearchData(xSql,agintOuenCnt,agstrOuenTbl,false)
			case SQL_SUCCESS
			    if agstrOuenTbl(0,0) <> "" and agstrOuenTbl(0,0) <> "0" then
					xUpdFlg = true
				end if
			case SQL_NG
			'エラー
				call csOutputLogTxt(err.number, "afUpdWorkOuen(crw.asp):" & err.Description & "【SQL】" & xSql, "Error","gbr040")
				exit function
			end select
			
			'**⑦B_応援F.実労働時間=B_勤怠F.実労働時間のとき、勤怠側の出勤日数を更新**
			if xUpdFlg = true then
				
				xSql = "UPDATE [SVB_勤怠集計表_従業員] SET "
				xSql = xSql & "[出勤日数] = " & cint(agstrTbl(9,xIndex)) + cint(agstrOuenTbl(0,0))
				xSql = xSql & " WHERE "
				xSql = xSql & " [SESSIONID] = '" & agstrSessionID & "' AND "
				xSql = xSql & " [作成日時]  = '" & agstrDateTime & "' AND "
				xSql = xSql & " [企業CD]    = " & agintKigyoCd & " AND "
				xSql = xSql & " [店舗CD]    = " & inTenpCd & " AND "
				xSql = xSql & " [部署CD]    = " & inBusyoCd & " AND "
				xSql = xSql & " [社員CD]    = " & inSyainCd & " AND "
				xSql = xSql & " [適用区分]  = " & agstrTbl(0,xIndex)
				
				objConn.execute xSql,xCnt
								
				'エラー
				if err<>0 then
					call csOutputLogTxt(err.number, "afUpdWorkOuen(crw.asp):" & err.Description & "【SQL】" & xSql, "Error","gbr040")
					exit Function
				end if
			end if
	
		next
	end if		
		
	afUpdWorkOuen = True
	
end function

function afoutWorkOuen(inIdx,inSyainKbn)
'************************************************************************
'*  関数名　　: afoutWorkOuen
'*  版数　　　: 001
'*  機能概要　: ワーク作成
'*  引数　　　: inIdx:添字,inSyainKbn:社員区分
'*  戻り値　　: SQL_DATA_NONE･･･ﾃﾞｰﾀ無し,SQL_NG･･･ﾃﾞｰﾀﾍﾞｰｽｴﾗｰ,SQL_SUCCESS…成功
'*  備考　　　: 
'*  更新履歴　: 2009/01/13 Rev 9.1.13 新規作成  by 北原
'*  更新履歴　: 2009/05/08 Rev 9.5.8 丸一日応援(他店からの応援)に行ったデータがある場合エラーとなる不具合修正 by M.Iiduka
'*  更新履歴　: 2009/07/07 Rev 9.7.7 社員名が表示されないﾊﾞｸﾞ修正  by 北原
'************************************************************************
	Dim xSql
	Dim xIdx
	'編集用
	Dim xSyainCd				'社員コード
	Dim xSyainNm				'社員名称
	Dim xSyainKbn				'社員区分
	Dim xJitudo					'実働時間計
	Dim xJinkenhi				'人件費
	Dim xJinkenhiRui			'人件費累計
	Dim xBusyoCd				'部署CD
	Dim xBusyoNm				'部署名称
	Dim xKanriKubunCd			'管理区分CD
	Dim xKanriKubunNm			'管理区分名称
	Dim xOuenDateFr             '日付Fr
	Dim xOuenDateTo             '日付To
	Dim xOuenJitudo             'B_応援F.実労働時間
	Dim xOuenTan1               'B_応援F.単価1時間
	Dim xOuenTan2               'B_応援F.単価2時間
	Dim xOuenTan3               'B_応援F.単価3時間
	Dim xOuenTan4               'B_応援F.単価4時間
	Dim xOuenJinkenhi           'B_応援F.人件費
	Dim xOuenJinkenhiRui        '応援Fの人件費累計
	Dim xOuenNisu               '応援回数
	Dim xOuenTempoCd            '応援元店舗CD
	Dim xOuenTempoNm            '応援元店舗名称
	Dim agintOuenCnt
	Dim agstrOuenTbl()
	
	afoutWorkOuen = SQL_NG
	
    '**応援入りﾃﾞｰﾀ取得**	
	xSql = ""
	xSql = xSql & "SELECT"
	xSql = xSql & " B_応援F.社員CD"
	xSql = xSql & ",M_社員.氏名"
	xSql = xSql & ",M_社員.社員区分"
	xSql = xSql & ",ISNULL(B_応援F.部署CD, 0) AS 部署CD, ISNULL(M_部署.部署名称, '') AS 部署名称 "
	xSql = xSql & ",ISNULL(M_社員.管理区分, 0) AS 管理区分CD, ISNULL(M_管理区分.管理区分名称, '') AS 管理区分名称 "
	xSql = xSql & ",SUM(ISNULL(B_応援F.実労働時間,0)) AS 実労働時間応援"			
	xSql = xSql & ",SUM(ISNULL(B_応援F.単価1時間,0)) AS 単価1時間応援"			
	xSql = xSql & ",SUM(ISNULL(B_応援F.単価2時間,0)) AS 単価2時間応援"			
	xSql = xSql & ",SUM(ISNULL(B_応援F.単価3時間,0)) AS 単価3時間応援"			
	xSql = xSql & ",SUM(ISNULL(B_応援F.単価4時間,0)) AS 単価4時間応援"				
	xSql = xSql & ",COUNT(DISTINCT B_応援F.年月日) AS 出勤日数応援"
	xSql = xSql & ",SUM(ISNULL(B_応援F.人件費,0)) AS 人件費応援 "
	xSql = xSql & ",M_店舗.店舗CD "
	xSql = xSql & ",M_店舗.店舗名称 "
	xSql = xSql & "FROM B_応援F "
	
	if cint(agintHyoujiSyozoku) = 0 then
		'現所属が選択されてい場合
		xSql = xSql & " LEFT JOIN (SELECT 企業CD, 社員CD, 氏名, 社員区分, 管理区分 "
		xSql = xSql & " , CASE WHEN 新店舗開始日 IS NULL OR 新店舗開始日 = '9999/99/99' OR 新店舗開始日 > '" & Format(now, "yyyy/mm/dd") & "' "
		xSql = xSql & "		THEN 部署CD ELSE 新部署CD END AS 部署CD "
		xSql = xSql & " , CASE WHEN 新店舗開始日 IS NULL OR 新店舗開始日 = '9999/99/99' OR 新店舗開始日 > '" & Format(now, "yyyy/mm/dd") & "' "
		xSql = xSql & "		THEN 店舗CD ELSE 新店舗CD END AS 店舗CD "
		xSql = xSql & " FROM M_社員) AS M_社員 ON "
	else
		'実績入力が選択されている場合
		xSql = xSql & "LEFT JOIN M_社員 ON"
	end if
	
	xSql = xSql & " B_応援F.企業CD = M_社員.企業CD"
	xSql = xSql & " AND B_応援F.社員CD = M_社員.社員CD "
	xSql = xSql & " LEFT JOIN (SELECT 企業CD,社員CD, "
	xSql = xSql & " CASE WHEN 新店舗開始日 IS NULL OR 新店舗開始日 = '9999/99/99' OR 新店舗開始日 > '" & Format(now, "yyyy/mm/dd") & "' "
	xSql = xSql & "		THEN 店舗CD ELSE 新店舗CD END AS 店舗CD "
	xSql = xSql & " FROM M_社員) AS 応援元社員情報 ON "
	xSql = xSql & " B_応援F.企業CD = 応援元社員情報.企業CD"
	xSql = xSql & " AND B_応援F.社員CD = 応援元社員情報.社員CD "
	xSql = xSql & "LEFT JOIN M_店舗 ON"
	xSql = xSql & " M_店舗.企業CD = 応援元社員情報.企業CD"
	xSql = xSql & " AND M_店舗.店舗CD = 応援元社員情報.店舗CD "
	xSql = xSql & " LEFT JOIN (SELECT * FROM M_部署 WHERE 企業CD = " & agintKigyoCd & ") AS M_部署 ON "
	xSql = xSql & " B_応援F.企業CD = M_部署.企業CD AND B_応援F.部署CD = M_部署.部署CD "
	xSql = xSql & " LEFT JOIN (SELECT * FROM M_管理区分 WHERE 企業CD = " & agintKigyoCd & ") AS M_管理区分 ON "
	xSql = xSql & " B_応援F.企業CD = M_管理区分.企業CD AND M_社員.管理区分 = M_管理区分.管理区分CD "
	xSql = xSql & " LEFT JOIN B_勤怠F ON"
	xSql = xSql & " B_応援F.企業CD = B_勤怠F.企業CD AND "
	xSql = xSql & " B_応援F.社員CD = B_勤怠F.社員CD AND "
	xSql = xSql & " B_応援F.年月日 = B_勤怠F.年月日 "
	xSql = xSql & "WHERE"
	xSql = xSql & " B_応援F.企業CD = " & agintKigyoCd
	xSql = xSql & " AND B_応援F.店舗CD = " & agTenpTb(T_COL_TENP_CD,inIdx)
    xSql = xSql & " AND B_勤怠F.店舗CD <> " & agTenpTb(T_COL_TENP_CD,inIdx)	
	
	'社員区分
	if inSyainKbn = 0 then
		xSql = xSql & " AND M_社員.社員区分 = 0" 
	elseif inSyainKbn = 1 then
		xSql = xSql & " AND M_社員.社員区分 > 0"
	end if 

	'部署
	If cstr(Trim(agintBusyoCd)) <> "0" then
		xSql = xSql & " AND B_応援F.部署CD IN (" & agintBusyoCd & ") "
	end if
	' 管理区分
	If cstr(Trim(agintKanriKubunCd)) <> "0" then
		xSql = xSql & " AND M_社員.管理区分 IN (" & agintKanriKubunCd & ") "
	end if
			
	'対象月度の日付範囲
	if agintHizukePhase = 0 then
		xOuenDateFr = agstrDateF
		xOuenDateTo = agstrDateT
    else
		xOuenDateFr = agstrHizuke_Start
		xOuenDateTo = agstrHizuke_End
    end if
    
    xSql = xSql & " AND B_応援F.年月日 BETWEEN '" & xOuenDateFr & "' AND '" & xOuenDateTo & "'"
	xSql = xSql & " GROUP BY "
	xSql = xSql & " B_応援F.社員CD"
	xSql = xSql & ",M_社員.氏名"
	xSql = xSql & ",M_社員.社員区分"
	xSql = xSql & ",B_応援F.店舗CD "
	xSql = xSql & ", B_応援F.部署CD, M_部署.部署名称, M_社員.管理区分, M_管理区分.管理区分名称, M_店舗.店舗CD, M_店舗.店舗名称 "
			
	xSql = xSql & " ORDER BY"
	xSql = xSql & " B_応援F.社員CD,部署CD"

	'SQL実行
	select case cfMkArraySearchData(xSql,agintOuenCnt,agstrOuenTbl,false)
	case SQL_NG
	'エラー
		call csOutputLogTxt(err.number, "afoutWorkOuen(crw.asp):" & err.Description & "【SQL】" & xSql, "Error","gbr040")
		exit function
	case SQL_DATA_NONE
	'該当データなし 
		afoutWorkOuen = SQL_DATA_NONE
		exit function
	end select
		
	for agWorkIdx = 0 to agintOuenCnt - 1 
				
		xSyainCd = agstrOuenTbl(0,agWorkIdx)		'社員コード
		xSyainNm = agstrOuenTbl(1,agWorkIdx)		'社員名称
		xSyainKbn = agstrOuenTbl(2,agWorkIdx)		'社員区分
		xBusyoCd = agstrOuenTbl(3, agWorkIdx)		'部署CD
		xBusyoNm = agstrOuenTbl(4, agWorkIdx)		'部署名称
		xKanriKubunCd = agstrOuenTbl(5,agWorkIdx)	'管理区分CD
		xKanriKubunNm = agstrOuenTbl(6,agWorkIdx)	'管理区分名称
		xOuenJitudo	= agstrOuenTbl(7,agWorkIdx)	    'B_応援F.実労働時間
		xOuenTan1 = agstrOuenTbl(8,agWorkIdx)	    'B_応援F.単価1時間
		xOuenTan2 = agstrOuenTbl(9,agWorkIdx)		'B_応援F.単価2時間
		xOuenTan3 = agstrOuenTbl(10,agWorkIdx)		'B_応援F.単価3時間
		xOuenTan4 = agstrOuenTbl(11,agWorkIdx)		'B_応援F.単価4時間
		xOuenNisu = agstrOuenTbl(12, agWorkIdx)		'出勤日数応援
		xOuenJinkenhi = agstrOuenTbl(13,agWorkIdx)	'B_応援F.人件費
		xOuenTempoCd = agstrOuenTbl(14, agWorkIdx)  '応援元店舗CD
		xOuenTempoNm = agstrOuenTbl(15, agWorkIdx)  '応援元店舗名称
		
		if clng(xOuenJitudo) > 0 Then
			
			'**応援人件費累計取得**
			xOuenJinkenhiRui = afGetJinkenhikeiOuen(agintKigyoCd,agTenpTb(T_COL_TENP_CD,inIdx),xSyainCd,mid(agstrNengetu,1,4),xOuenDateTo,2)
			if xOuenJinkenhiRui = "" then
				exit function
			end if
	
			'**応援ﾃﾞｰﾀﾜｰｸ作成及び実労働時間更新処理**
			if afInsWorkOuen(agTenpTb(T_COL_TENP_CD,inIdx),agTenpTb(T_COL_TENP_NM,inIdx), _
					xSyainCd,xSyainNm,xSyainKbn,xJitudo,xOuenJitudo,xOuenTan1,xOuenTan2,xOuenTan3,xOuenTan4,_
					xOuenNisu,xOuenJinkenhi,xOuenJinkenhiRui,xOuenTempoCd,xOuenTempoNm, _
					xBusyoCd,xBusyoNm,xKanriKubunCd,xKanriKubunNm,2,"") = false then
				exit function
			end if
			
		end if
		
	next
	
	afoutWorkOuen = SQL_SUCCESS
	
end function

function afgetTekiyoNm(inKbn)
'************************************************************************
'*  関数名　　: afgetTekiyoNm
'*  版数　　　: 001
'*  機能概要　: 適用名を戻す
'*  引数　　　: inKbn:適用区分
'*  戻り値　　: 適用名
'*  備考　　　:
'*  更新履歴　: 2005/04/04 Ver 001 版数を001とする  by nishimura
'*            : 2009/01/13 Rev 9.1.13 応援入力支援機能追加 by 北原
'************************************************************************
	
	select case inKbn
	case "0"
		afgetTekiyoNm = "基本"
	case "1"
		afgetTekiyoNm = "土曜"
	case "2"
		afgetTekiyoNm = "日祝"
	case "3"
		afgetTekiyoNm = "SP1"
	case "4"
		afgetTekiyoNm = "SP2"
	case "5"
		afgetTekiyoNm = "SP3"
	case "6"
		afgetTekiyoNm = "応援"
	end select
	
end function

function afgetSyaKbnNm(inKbn)
'************************************************************************
'*  関数名　　: afgetSyaKbnNm
'*  版数　　　: 001
'*  機能概要　: 社員区分名を戻す
'*  引数　　　: inKbn:社員区分
'*  戻り値　　: 適用名
'*  備考　　　:
'*  更新履歴　: 2005/04/04 Ver 001 版数を001とする  by nishimura
'************************************************************************
	
	select case inKbn
	case "0"
		afgetSyaKbnNm = "社"
	case "1"
		afgetSyaKbnNm = "PA"
	case "2"
		afgetSyaKbnNm = "A"
	end select
	
end function

function afSetTankaTime(inTempcd,inGyotaicd,byRef outTimeKbn(),byRef outTimeUp(),byRef outTimeDate(),byRef outTankaSet(),byRef outKihonKbn(),byRef outKihonUp()) 
'************************************************************************
'*  関数名　　: afSetTankaTime()
'*  版数　　　: 5.3.9
'*  機能概要　: 単価時間１～４取得
'*  引数　　　: inTempcd:店舗CD,inGyotaicd:業態CD,
'*        　　: outTimeKbn(0～5,0～3):単価設定区分,outTimeUp(0～5,0～3):Up幅
'*        　　: outTimeDate(0～5,0～3):特殊日付,outTankaSet:(0～5,0～3):単価設定判定
'*        　　: outKihonKbn(0～5):基本単価区分,outKihonUp(0～5):基本単価Up幅
'*  戻り値　　: True:成功,False:失敗
'*  備考　　　:
'*  更新履歴　: 2005/03/09 Ver 001 版数を001とする by nishimura
'************************************************************************
Dim xIdx				'ｶｳﾝﾀ
Dim xIdx2				'ｶｳﾝﾀ

    afSetTankaTime = False   '戻値初期化
	
	'変数の初期化
	for xIdx = 0 to 5
		for xIdx2 = 0 to 3
			outTimeKbn(xIdx,xIdx2) = 1
			outTimeUp(xIdx,xIdx2) = 0
			outTankaSet(xIdx,xIdx2) = 0			'Off
		next
		for xIdx2 = 0 to 1
			outTimeDate(xIdx,xIdx2) = ""
		next
		outKihonKbn(xIdx) = 1
		outKihonUp(xIdx) = 0
	next
	
	'0:店舗検索、1:業態検索、2:企業検索
	for xIdx2 = 0 to 2
		
		for xIdx = 0 to agintTankaTimeCnt - 1 
			
			'------------------------------------
			'店舗・業態・企業一致データ検索
			'------------------------------------
			if (xIdx2 = 0 and cstr(inTempcd) = cstr(agTankaTime(COL_TENP,xIdx))) or (xIdx2 = 1 and cstr(inGyotaicd) = cstr(agTankaTime(COL_GYOTAI,xIdx)) and cstr(agTankaTime(COL_TENP,xIdx)) = "0") or (xIdx2 = 2 and cstr(agTankaTime(COL_GYOTAI,xIdx)) = "0" and cstr(agTankaTime(COL_TENP,xIdx)) = "0") then
				
				'単価設定判定
				if agTankaTime(COL_TIME_STA1,xIdx) <> "" then
					outTankaSet(cint(agTankaTime(COL_TEKIYOKBN,xIdx)),0) = 1		'On
				end if
				if agTankaTime(COL_TIME_STA2,xIdx) <> "" then
					outTankaSet(cint(agTankaTime(COL_TEKIYOKBN,xIdx)),1) = 1		'On
				end if
				if agTankaTime(COL_TIME_STA3,xIdx) <> "" then
					outTankaSet(cint(agTankaTime(COL_TEKIYOKBN,xIdx)),2) = 1		'On
				end if
				if agTankaTime(COL_TIME_STA4,xIdx) <> "" then
					outTankaSet(cint(agTankaTime(COL_TEKIYOKBN,xIdx)),3) = 1		'On
				end if
				
				'基本・土日・日祭日・ＳＰ３～１をｾｯﾄ
				outTimeKbn(cint(agTankaTime(COL_TEKIYOKBN,xIdx)),0) = agTankaTime(COL_TIME_KBN1,xIdx)
				outTimeKbn(cint(agTankaTime(COL_TEKIYOKBN,xIdx)),1) = agTankaTime(COL_TIME_KBN2,xIdx)
				outTimeKbn(cint(agTankaTime(COL_TEKIYOKBN,xIdx)),2) = agTankaTime(COL_TIME_KBN3,xIdx)
				outTimeKbn(cint(agTankaTime(COL_TEKIYOKBN,xIdx)),3) = agTankaTime(COL_TIME_KBN4,xIdx)
				outTimeUp(cint(agTankaTime(COL_TEKIYOKBN,xIdx)),0) = agTankaTime(COL_TIME_UP1,xIdx)
				outTimeUp(cint(agTankaTime(COL_TEKIYOKBN,xIdx)),1) = agTankaTime(COL_TIME_UP2,xIdx)
				outTimeUp(cint(agTankaTime(COL_TEKIYOKBN,xIdx)),2) = agTankaTime(COL_TIME_UP3,xIdx)
				outTimeUp(cint(agTankaTime(COL_TEKIYOKBN,xIdx)),3) = agTankaTime(COL_TIME_UP4,xIdx)
				outTimeDate(cint(agTankaTime(COL_TEKIYOKBN,xIdx)),0) = agTankaTime(COL_DATE_S,xIdx)
				outTimeDate(cint(agTankaTime(COL_TEKIYOKBN,xIdx)),1) = agTankaTime(COL_DATE_E,xIdx)
				outKihonKbn(cint(agTankaTime(COL_TEKIYOKBN,xIdx))) = agTankaTime(COL_KIHON_KBN,xIdx)
				outKihonUp(cint(agTankaTime(COL_TEKIYOKBN,xIdx))) = agTankaTime(COL_KIHON_UP,xIdx)
				
				'平日(平日設定が存在する事を前提とする。)
				if agTankaTime(COL_TEKIYOKBN,xIdx) = "0" then
					
					afSetTankaTime = true   '戻値初期化
					exit function
					
				end if

			end if
		
		next
	next 
	
	afSetTankaTime = true				'戻値初期化
	outTankaSet(0,0) = 1				'単価が全く設定されていない場合
	
end function

function afGetTankaTime() 
'************************************************************************
'*  関数名　　: afGetTankaTime()
'*  版数　　　: 5.3.9
'*  機能概要　: M_単価時間設定から単価時間１～４を取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2005/03/09 Ver 001 版数を001とする by nishimura
'*          　: Rev 12.5.29 FCｼﾞｰで店舗指定したときに、単価設定が正しく取得できていなかったバグ対応 by 土井
'************************************************************************
Dim xIdx				'ｶｳﾝﾀ
Dim xWhereFlg
Dim xTenpo

    afGetTankaTime = False   '戻値初期化
	xWhereFlg = 0
	
	'M_単価時間設定からデータ抽出
	
	xStr = "SELECT [業態CD], [店舗CD], [適用区分]"
	xStr = xStr & ", [特殊日付FROM], [特殊日付TO] "
	xStr = xStr & ", [単価1UP設定区分], [単価2UP設定区分], [単価3UP設定区分], [単価4UP設定区分]"
	xStr = xStr & ", [単価1UP設定], [単価2UP設定], [単価3UP設定], [単価4UP設定]"
	xStr = xStr & ", [単価1開始時間], [単価2開始時間], [単価3開始時間], [単価4開始時間]"
	xStr = xStr & ", [基本単価UP設定区分], [基本単価UP設定]"
	
	xStr = xStr & "FROM [M_単価時間設定]"
	xStr = xStr & " WHERE 企業CD = " & agintKigyoCd
	
	'店舗CD指定
	if (trim(agstrSelTenpo) <> "0") then
		'Rev 12.5.29 FCｼﾞｰで店舗指定したときに、単価設定が正しく取得できていなかったバグ対応
		Select Case Cint(agintScreenId)
		Case 1,2,3
			xTenpo = split(agstrSelTenpo,",")
			xStr = xStr & " and right('0000000' + convert(varchar,企業CD),8)"
			xStr = xStr & "   + right('000' + convert(varchar,店舗CD),4) in ('000000000000',"			
			for xIdx = 0 to ubound(xTenpo)
				if xIdx <> ubound(xTenpo) then
					xStr = xStr & "'" & trim(xTenpo(xIdx)) & "',"
				else
					xStr = xStr & "'" & trim(xTenpo(xIdx)) & "')"
				end if 
			next					
		Case else
			xStr = xStr & " AND 店舗CD IN ( 0," & agstrSelTenpo & ")"
		end select		
		'xStr = xStr & " AND 店舗CD IN ( 0," & agstrSelTenpo & ")"
	end if
	
	xStr = xStr & " ORDER BY 業態CD DESC,店舗CD DESC,適用区分 DESC"

	select case cfMkArraySearchData(xStr,agintTankaTimeCnt,agTankaTime,false)
	case SQL_NG
	'エラー
		call csOutputLogTxt(err.number, "afGetTankaTime(crw.asp):" & err.Description & "【SQL】" & xStr, "Error","gbr040")
		call asDisplayMsg(99)
		exit function
	case SQL_DATA_NONE
	'検索データなし
		
		agintTankaTimeCnt = 1
		Redim agTankaTime(COL_KIHON_UP,0)
		
		agTankaTime(COL_GYOTAI,0) = 0
		agTankaTime(COL_TENP,0) = 0
		agTankaTime(COL_TEKIYOKBN,0) = 0
		agTankaTime(COL_TIME_KBN1,0) = 0
		agTankaTime(COL_TIME_KBN2,0) = 0
		agTankaTime(COL_TIME_KBN3,0) = 0
		agTankaTime(COL_TIME_KBN4,0) = 0
		agTankaTime(COL_TIME_UP1,0) = 0
		agTankaTime(COL_TIME_UP2,0) = 0
		agTankaTime(COL_TIME_UP3,0) = 0
		agTankaTime(COL_TIME_UP4,0) = 0
		agTankaTime(COL_TIME_STA1,0) = "00:00"
		agTankaTime(COL_TIME_STA2,0) = ""
		agTankaTime(COL_TIME_STA3,0) = ""
		agTankaTime(COL_TIME_STA4,0) = ""
		agTankaTime(COL_KIHON_KBN,0) = 0
		agTankaTime(COL_KIHON_UP,0) = 0
		
	end select

	afGetTankaTime = true	'戻値設定  
	
end function

function afGetJinkenhikei(inTenpcd,inSyainCd,inSyainKbn,inSimeYm)
'************************************************************************
'*  関数名　　: afGetJinkenhikei()
'*  版数　　　: 5.3.9
'*  機能概要　: 人件費累計を取得
'*  引数　　　: inTenpcd:店舗コード,inSyainCd:社員コード,
'*      　　　: inSyainKbn:社員区分,inSimeYm:勤怠締月度
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2005/03/09 Ver 001 版数を001とする by nishimura
'*            : 2012/04/16 Ver 002 日付範囲指定時に検索条件の当年に締が行われている場合に人件費累計が正しく行われないバグ修正 by 山村
'************************************************************************
Dim xIdx
Dim xintTempCnt
Dim xTemp()
Dim xStr
Dim xSimeYm_Fr
Dim xSimeYm_To
Dim xOutYm_Fr
Dim xOutYm_To
Dim xJinkenhi

    afGetJinkenhikei = ""		'戻値初期化
	
	'月度指定時
	'2012/04/16 by yamamura -s
'	if agintHizukePhase = 0 then
		'勤怠締月度の開始日・終了日を取得
		if inSyainKbn = 0 then
			'社員
			if inSimeYm <> "" then
				call csGetGetudoDate(inSimeYm,agstrShimebi(0,0),agstrShimebi(1,0),xSimeYm_Fr,xSimeYm_To)
			end if
			'画面年月の開始日・終了日をｾｯﾄ
			xOutYm_Fr = agstrDateF
			xOutYm_To = agstrDateT
		else
			'PA/A
			if inSimeYm <> "" then
				call csGetGetudoDate(inSimeYm,agstrShimebi(3,0),agstrShimebi(4,0),xSimeYm_Fr,xSimeYm_To)
			end if
			'画面年月の開始日・終了日をｾｯﾄ
			xOutYm_Fr = agstrDateFPA
			xOutYm_To = agstrDateTPA
		end if
	'else
	if agintHizukePhase <> 0 then
	'日付範囲指定時
		xOutYm_Fr = agstrHizuke_Start
		xOutYm_To = agstrHizuke_End
	end if
	'2012/04/16 by yamamura -e
		
	'1月度を出力する場合
	if cint(mid(agstrNengetu,6,2)) = 1 then
		
		'----------------------------------------------------------------
		'対象ﾌｧｲﾙ:B_勤怠F
		'対象期間:画面月度開始日 < 01/01  → 画面年/01/01～画面月度終了日
''		'        :01/01 <= 画面月度開始日 → 画面月度開始日～画面月度終了日
		'----------------------------------------------------------------
		xStr = "SELECT SUM(ISNULL(B_勤怠F.人件費,0)) AS 人件費累計 "
		xStr = xStr & "FROM B_勤怠F "
		xStr = xStr & "WHERE"
		xStr = xStr & " B_勤怠F.企業CD = " & agintKigyoCd
		xStr = xStr & " AND B_勤怠F.社員CD = " & inSyainCd
		xStr = xStr & " AND B_勤怠F.年月日 BETWEEN '" & mid(agstrNengetu,1,4) & "/01/01' AND '" & xOutYm_To & "'"
		
	'画面年で締処理されていない場合
	elseif inSimeYm = "" or mid(inSimeYm,1,4) <> mid(agstrNengetu,1,4) then
		
		'----------------------------------------------------------------
		'対象ﾌｧｲﾙ:B_勤怠F
		'対象期間:画面年/01/01～画面月度終了日
		'----------------------------------------------------------------
		xStr = "SELECT SUM(ISNULL(B_勤怠F.人件費,0)) AS 人件費累計 "
		xStr = xStr & "FROM B_勤怠F "
		xStr = xStr & "WHERE"
		xStr = xStr & " B_勤怠F.企業CD = " & agintKigyoCd
		xStr = xStr & " AND B_勤怠F.社員CD = " & inSyainCd
		If Mid(agstrNengetu, 6, 2) = "12" Then
			xStr = xStr & " AND B_勤怠F.年月日 BETWEEN '" & mid(agstrNengetu,1,4) & "/01/01' AND '" & Mid(agstrNengetu, 1, 4) & "/12/31'"
		Else
			xStr = xStr & " AND B_勤怠F.年月日 BETWEEN '" & mid(agstrNengetu,1,4) & "/01/01' AND '" & xOutYm_To & "'"
		End If
		
	else
		
		'----------------------------------------------------------------
		'対象ﾌｧｲﾙ:B_勤怠集計F
		'対象期間:勤怠締済月度
		'----------------------------------------------------------------
		xStr = "SELECT ISNULL(B_勤怠締集計F.人件費累計,0) AS 人件費累計 "
		xStr = xStr & "FROM B_勤怠締集計F "
		xStr = xStr & "WHERE"
		xStr = xStr & " B_勤怠締集計F.企業CD = " & agintKigyoCd
		xStr = xStr & " AND B_勤怠締集計F.社員CD = " & inSyainCd
		xStr = xStr & " AND B_勤怠締集計F.年月 = '" & inSimeYm & "'"
		
		'12月度を出力する場合
		if cint(mid(agstrNengetu,6,2)) = 12 then
			
			'----------------------------------------------------------------
			'対象ﾌｧｲﾙ:B_勤怠F
			'対象期間:画面月度終了日 < 01/01  → 勤怠締済月度翌月～画面月度終了日
			'        :01/01 <= 画面月度終了日 → 勤怠締済月度翌月～画面年/12/31
			'----------------------------------------------------------------
			xStr = xStr & " UNION "
			xStr = xStr & "SELECT SUM(ISNULL(B_勤怠F.人件費,0)) AS 人件費累計 "
			xStr = xStr & "FROM B_勤怠F "
			xStr = xStr & "WHERE"
			xStr = xStr & " B_勤怠F.企業CD = " & agintKigyoCd
			xStr = xStr & " AND B_勤怠F.社員CD = " & inSyainCd
			if mid(xOutYm_To,6,2) = "01" then
				xStr = xStr & " AND B_勤怠F.年月日 BETWEEN '" & dateadd("m",1,xSimeYm_Fr) & "' AND '" & mid(agstrNengetu,1,4) & "/12/31'"
			else
				xStr = xStr & " AND B_勤怠F.年月日 BETWEEN '" & dateadd("m",1,xSimeYm_Fr) & "' AND '" & xOutYm_To & "'"
			end if
			
		else
		
			'----------------------------------------------------------------
			'対象ﾌｧｲﾙ:B_勤怠F
			'対象期間:勤怠締済月度翌月～画面月度終了日
			'----------------------------------------------------------------
			xStr = xStr & " UNION "
			xStr = xStr & "SELECT SUM(ISNULL(B_勤怠F.人件費,0)) AS 人件費累計 "
			xStr = xStr & "FROM B_勤怠F "
			xStr = xStr & "WHERE"
			xStr = xStr & " B_勤怠F.企業CD = " & agintKigyoCd
			xStr = xStr & " AND B_勤怠F.社員CD = " & inSyainCd
			xStr = xStr & " AND B_勤怠F.年月日 BETWEEN '" & dateadd("m",1,xSimeYm_Fr) & "' AND '" & xOutYm_To & "'"
		
		end if

	end if

	select case cfMkArraySearchData(xStr,xintTempCnt,xTemp,false)
	case SQL_NG
	'エラー
		call csOutputLogTxt(err.number, "afGetJinkenhikei(crw.asp):" & err.Description & "【SQL】" & xStr, "Error","gbr040")
		exit function
	case SQL_DATA_NONE
	'検索データなし
		afGetJinkenhikei = 0
		exit function
	end select
	
	xJinkenhi = 0
	for xIdx = 0 to xintTempCnt - 1
		if xTemp(0,xIdx) <> "" then
			xJinkenhi = xJinkenhi + ccur(xTemp(0,xIdx))
		end if
	next 
	
	afGetJinkenhikei = xJinkenhi
	
end function

%>
<%
function afWorkUpdate()
'************************************************************************
'*  関数名　　: afWorkUpdate()
'*  版数　　　: 5.3.9
'*  機能概要　: ワークの残りの項目をUPDATE
'*  引数　　　: 無し
'*  戻り値　　: TRUE 成功 FALSE 失敗
'*  備考　　　:
'*  更新履歴　: 2010/02/08 Ver 10.2.8　SVF化対応 by 大庭
'************************************************************************

afWorkUpdate = false
	
	Dim xSql
	Dim xCnt
	Dim xstrJoinSql
	Dim xstrItemKigyoCD_L
	Dim xstrItemKigyoNM_L
	Dim xstrItemKigyoNM_R
	Dim xstrItemTenpoNM		
	
	On Error Resume Next
		
	
	'----------------------------------------------
	'①帳票表示設定を取得
	'----------------------------------------------
	If Not cfGetRptDispConf(Trim(Session("wk_ComCD")), Trim(Session("wk_BrcCD")), trim(Session("wk_ComType")), "WK", "企業CD", "店舗CD" _
						, xstrJoinSql, xstrItemKigyoCD_L, xstrItemKigyoNM_L, xstrItemKigyoNM_R _
						, xstrItemTenpoNM, False) Then
		'エラー	
		call csOutputLogTxt(err.number, "afInsWork(meisai.asp):帳票表示設定取得エラー(" & err.Description & ")", "Error",SESSION("PROCID"))
		call asErrorHTML(99)
		exit Function		
	End If	

	'締めが終わっていれば集計ﾌｧｲﾙに持つ単価をもってくる(FROM日付判断)
	xSql = "UPDATE SVB_勤怠集計表_従業員 SET "
	xSql = xSql & " 単価1=CASE WHEN SVB_勤怠集計表_従業員.社員区分 = 0 THEN "
	xSql = xSql & "(CASE WHEN B_勤怠締集計社員F.企業CD IS NULL THEN round(SVB_勤怠集計表_従業員.単価1,0) ELSE "
	xSql = xSql & " (CASE WHEN B_勤怠締集計社員F.新単価開始日<='" & agstrDateF & "' THEN round(B_勤怠締集計社員F.新単価1,0) ELSE round(B_勤怠締集計社員F.単価1,0) END) END) ELSE"
	xSql = xSql & "(CASE WHEN B_勤怠締集計PAF.企業CD IS NULL THEN round(SVB_勤怠集計表_従業員.単価1,0) ELSE "
	xSql = xSql & " (CASE WHEN B_勤怠締集計PAF.新単価開始日<='" & agstrDateFPA & "' THEN round(B_勤怠締集計PAF.新単価1,0) ELSE round(B_勤怠締集計PAF.単価1,0) END) END) END"
	xSql = xSql & ",単価2=CASE WHEN SVB_勤怠集計表_従業員.社員区分 = 0 THEN "
	xSql = xSql & "(CASE WHEN B_勤怠締集計社員F.企業CD IS NULL THEN round(SVB_勤怠集計表_従業員.単価2,0) ELSE "
	xSql = xSql & " (CASE WHEN B_勤怠締集計社員F.新単価開始日<='" & agstrDateF & "' THEN round(B_勤怠締集計社員F.新単価2,0) ELSE round(B_勤怠締集計社員F.単価2,0) END) END) ELSE"
	xSql = xSql & "(CASE WHEN B_勤怠締集計PAF.企業CD IS NULL THEN round(SVB_勤怠集計表_従業員.単価2,0) ELSE "
	xSql = xSql & " (CASE WHEN B_勤怠締集計PAF.新単価開始日<='" & agstrDateFPA & "' THEN round(B_勤怠締集計PAF.新単価2,0) ELSE round(B_勤怠締集計PAF.単価2,0) END) END) END"
	xSql = xSql & ",単価3=CASE WHEN SVB_勤怠集計表_従業員.社員区分 = 0 THEN "
	xSql = xSql & "(CASE WHEN B_勤怠締集計社員F.企業CD IS NULL THEN round(SVB_勤怠集計表_従業員.単価3,0) ELSE "
	xSql = xSql & " (CASE WHEN B_勤怠締集計社員F.新単価開始日<='" & agstrDateF & "' THEN round(B_勤怠締集計社員F.新単価3,0) ELSE round(B_勤怠締集計社員F.単価3,0) END) END) ELSE"
	xSql = xSql & "(CASE WHEN B_勤怠締集計PAF.企業CD IS NULL THEN round(SVB_勤怠集計表_従業員.単価3,0) ELSE "
	xSql = xSql & " (CASE WHEN B_勤怠締集計PAF.新単価開始日<='" & agstrDateFPA & "' THEN round(B_勤怠締集計PAF.新単価3,0) ELSE round(B_勤怠締集計PAF.単価3,0) END) END) END"
	xSql = xSql & ",単価4=CASE WHEN SVB_勤怠集計表_従業員.社員区分 = 0 THEN "
	xSql = xSql & "(CASE WHEN B_勤怠締集計社員F.企業CD IS NULL THEN round(SVB_勤怠集計表_従業員.単価4,0) ELSE "
	xSql = xSql & " (CASE WHEN B_勤怠締集計社員F.新単価開始日<='" & agstrDateF & "' THEN round(B_勤怠締集計社員F.新単価4,0) ELSE round(B_勤怠締集計社員F.単価4,0) END) END) ELSE"
	xSql = xSql & "(CASE WHEN B_勤怠締集計PAF.企業CD IS NULL THEN round(SVB_勤怠集計表_従業員.単価4,0) ELSE "
	xSql = xSql & " (CASE WHEN B_勤怠締集計PAF.新単価開始日<='" & agstrDateFPA & "' THEN round(B_勤怠締集計PAF.新単価4,0) ELSE round(B_勤怠締集計PAF.単価4,0) END) END) END"
	
	xSql = xSql & ",企業CDL=" & xstrItemKigyoCD_L 
	xSql = xSql & ",企業名称L=" & xstrItemKigyoNM_L
	if right(session("ProcId"),1)="2" then 
		xSql = xSql & ",企業名称R=case when WK.企業CD = " & session("Wk_ComCd") & " then '' else " & xstrItemKigyoNM_R & " end"
	else
		xSql = xSql & ",企業名称R=" & xstrItemKigyoNM_R 
	end if		
	xSql = xSql & ",店舗名称=" & xstrItemTenpoNM
	
	xSql = xSql & ",実労働時間集計用=WK.実労働時間集計用"
	xSql = xSql & ",人件費集計用=WK.人件費集計用"
	xSql = xSql & ",人件費累計集計用=WK.人件費累計集計用"
	'xSql = xSql & ",社員区分名=WK.社員区分名"
		
	xSql = xSql & " FROM "
	xSql = xSql & "(select 企業CD,店舗CD,部署CD,社員CD,適用区分,応援区分,"
	xSql = xSql & " case when [出力行№]=0 then 実労働時間 else null end as 実労働時間集計用, "
	xSql = xSql & " case when [出力行№]=0 then 人件費 else null end as 人件費集計用, "
	xSql = xSql & " case when [出力行№]=0 then 人件費累計 else null end as 人件費累計集計用 "
	'xSql = xSql & " case when [出力行№]=0 then 社員区分名 else '' end as 社員区分名 "
	xSql = xSql & " FROM SVB_勤怠集計表_従業員"
	xSql = xSql & " WHERE SESSIONID = '" & agstrSessionID & "'"
	xSql = xSql & "   AND 作成日時 = '" & agstrDateTime & "'"	
	xSql = xSql & ") WK "
	
	xSql = xSql & " LEFT JOIN (SELECT * FROM B_勤怠締集計F "
	xSql = xSql & "              WHERE 年月='" & agstrNengetuS & "') B_勤怠締集計社員F  "
	xSql = xSql & "  ON  WK.企業CD = B_勤怠締集計社員F.企業CD "
	xSql = xSql & "  AND WK.社員CD = B_勤怠締集計社員F.社員CD "
	xSql = xSql & "  AND WK.適用区分 = B_勤怠締集計社員F.適用区分 "
	xSql = xSql & " LEFT JOIN (SELECT * FROM B_勤怠締集計F "
	xSql = xSql & "             WHERE 年月='" & agstrNengetuPA & "') B_勤怠締集計PAF "
	xSql = xSql & "  ON  WK.企業CD = B_勤怠締集計PAF.企業CD "
	xSql = xSql & "  AND WK.社員CD = B_勤怠締集計PAF.社員CD "
	xSql = xSql & "  AND WK.適用区分 = B_勤怠締集計PAF.適用区分 "

	xSql = xSql & xstrJoinSql
	xSql = xSql & " "
	xSql = xSql & "WHERE SESSIONID = '" & agstrSessionID & "'"
	xSql = xSql & "  AND 作成日時 = '" & agstrDateTime & "'"	
	xSql = xSql & "  AND SVB_勤怠集計表_従業員.企業CD=WK.企業CD"
	xSql = xSql & "  AND SVB_勤怠集計表_従業員.店舗CD=WK.店舗CD"
	xSql = xSql & "  AND SVB_勤怠集計表_従業員.部署CD=WK.部署CD"
	xSql = xSql & "  AND SVB_勤怠集計表_従業員.社員CD=WK.社員CD"
	xSql = xSql & "  AND SVB_勤怠集計表_従業員.適用区分=WK.適用区分"
	xSql = xSql & "  AND SVB_勤怠集計表_従業員.応援区分=WK.応援区分"

	objConn.execute xSql,xCnt
								
	'エラー
	if err<>0 then
		call csOutputLogTxt(err.number, "afWorkUpdate(crw.asp):" & err.Description & "【SQL】" & xSql, "Error","gbr040")
		exit Function
	end if


afWorkUpdate = true

end function

%>