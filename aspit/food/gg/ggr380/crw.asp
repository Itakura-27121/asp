<%@ Language=VBScript %>
<% option explicit%>
<%
'************************************************************************
'*  ファイル名  : crw.asp
'*  機能概要    : レポートのプレビュー画面を作成
'*  備考        : 
'*  更新履歴    : 2011/04/07 Ver 001 版数を001とする  by oisi
'*              : Rev 15.12.4  No.15_054 イートアンド様向け発注支援 平均出荷数算出の対象期間を『過去2週間』⇒『過去１か月間』に変更 by 吉村
'*              : Rev 15.12.4  発注勧告数による絞込みで平均出荷数を考慮できてない不具合対応 by 高木
'*              : Rev 15.12.4  理論在庫洗い替え処理の修正 by 高木
'*              :               - 未来日の伝なし出荷数が考慮できていない不具合対応（理論在庫洗い替え処理のタイミングを変更）
'*              :               - 入荷予定数を理論在庫数に加味する改修の不備対応
'*              : Rev 16.7.13  No.16_029 検品後の入庫予定数反映制御（#587） 理論在庫の算出方法修正 by 吉村
'*              : Rev 20.8.12  No.156 イートアンド様ホールディングス化に伴う分社化対応（s-1067） by 松尾
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/dispStatus.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp" -->
<%
Response.Buffer = true

'物流センター利用企業CD
Const P_CON_BUTSURYU_KIGYO_CODE = "92005000"
'レポート用変数
Dim rptServer
Dim fName
Dim bRunSuccess
Dim bHeaderAdded
Dim iWhichRpt
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = GG_STYLESHEET %>">
</head>

<script language="javascript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();
function asCloseWin()
{
    top.window.close();
}
function asReturnWin()
{
	document.form1.phase.value="0";
	document.form1.action='batch.asp';
	document.form1.target = "fraBatch";
	document.form1.submit();
}
function ajPrevOn(){
	//window.opener.parent.fraKensaku.frmKensaku.btnPreview.disabled=false;
	//window.opener.parent.fraKensaku.btnRunBatch.disabled=false;
	//window.opener.parent.fraKensaku.btnDownload.disabled=false;
}

//-->
</script>
<%
'共通変数
Dim agintComType				'利用区分

Dim agstrNengetsu				'対象年月
Dim agintButsuCenShiireCd		'物流ｾﾝﾀｰ仕入先CD
Dim agintButsuCenCd				'物流ｾﾝﾀｰCD
Dim agintKigyoCd				'所属企業CD
Dim agintEigyoshoCd				'営業所CD

Dim agintTaishoFlg				'対象期間
Dim agintTaishoYear				'対象年
Dim agintTaishoMonth			'対象月
Dim agintTaishoDay				'対象日
Dim agintTaishoDate				'対象期間From
Dim agintTaishoTo				'対象期間To
Dim agintTaishoPrevious			'対象前日
Dim agintTaishoLast				'対象期間の月末日
Dim agintTaishoCount			'対象期間の日数
Dim agintKijunYear				'基準年
Dim agintKijunMonth				'基準月
Dim agintKijunDay				'基準日
Dim agintShokaYear				'消化年
Dim agintShokaMonth				'消化月
Dim agintShokaDay				'消化日

Dim agintGroupCd		'取扱商品ｸﾞﾙｰﾌﾟ
Dim agintShiiresakiCd			'仕入先CD
Dim agintDaibunruiCd			'大分類CD
Dim agstrSyokuzaiCdFrom			'食材CD_From
Dim agstrSyokuzaiCdTo			'食材CD_To
Dim agstrSyokuzaiName			'食材名

Dim agintGassanFlg				'合算値表示フラグ
Dim agintShiboriFlg				'絞込み条件フラグ
Dim agintShiboriNissu			'絞込み日数
Dim agintShiboriShukkasu		'絞込み出荷数
Dim agintShiboriShokaFlg		'消化日、以前/以降
Dim agintShukkaYosoku			'出荷予測
Dim agintPageShoku				'改ページ条件(食材単位)
Dim agintPageButsu				'改ページ条件(物流ｾﾝﾀｰ単位)

Dim agintError					'ｴﾗｰ処理ｺｰﾄﾞ
Dim agstrSessionID				'SESSIONID   
Dim agstrSysDate				'ｼｽﾃﾑ日付

Dim apDataFlg					'データ有無ﾌﾗｸﾞ

Dim apEditFlg					'出力形式ﾌﾗｸﾞ

Dim agstrProcId					'プログラムID

'表示内容CD
Const HYOJICD_NYUKAYOTEI = 1
Const HYOJICD_NYUKA = 2
Const HYOJICD_SHUKKA = 3
Const HYOJICD_DENNASHI = 4
Const HYOJICD_JITSUZAIKO = 5
Const HYOJICD_RIRONZAIKO = 6
Const HYOJICD_SAI = 7
Const HYOJICD_MIKENPIN_NYUKAYOTEI = 9

	call asMain

Sub asMain()
'************************************************************************
'*  関数名      : Sub asMain()
'*  機能概要    : ﾒｲﾝ処理
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : 2011/04/07 Rev 11.4.7 新規作成  by oisi
'*              : Rev 16.7.13  No.16_029 検品後の入庫予定数反映制御（#587） 理論在庫の算出方法修正 by 吉村
'************************************************************************
Dim xKigyoData()    '処理対象企業
Dim xDisplayCdList  '表示内容CDのリスト
Dim xDisplayCd      '表示内容CD

	'ｾｯｼｮﾝﾁｪｯｸ
	if not cfSessionChk then exit sub
	
	'プログラムID
	agstrProcId = SESSION("PROCID")
	apEditFlg = Request("hidEditFlg")
	
	if apEditFlg = "1" then
'☆☆☆　Satus表示　☆☆☆☆
	apcntStatus=20
	call csSetPGSTATUS_H()
'☆☆☆　Satus表示　☆☆☆☆
	end if
	
	'DB接続
	if Not(cfConnectDatabase) then
		call asErrorHTML(99)
		exit sub
	end if
	
	if apEditFlg = "1" then
'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_Bar(1)
'☆☆☆　Satus表示　☆☆☆☆
	end if
	
	Server.ScriptTimeout=180
	'ｾｯｼｮﾝID、WK作成日時    
    agstrSessionID	= session.SessionID     'セッションID   
	agstrSysDate = cfSetDatetime()			'システム日付

	'操作監視履歴(検索開始)
	if PG_KANSHI="ON" then
		call cfSrchWriteLog(false,agstrSysDate)
	end if
	
	apDataFlg=false
	
	'全画面からの引数取得
	agintComType = Session("WK_ComType")
	agintKigyoCd = Session("WK_ComCD")
	agintEigyoshoCd = Session("WK_BrcCD")
	if InStr(Request("selButsuryu"),"NOSELECT") <> 0 or Request("selButsuryu") = Empty then
		agintButsuCenCd = "NOSELECT"
	else
		agintButsuCenCd = "'" & Replace(Request("selButsuryu"),", ","','") & "'"
	end if
	'日付いろいろ
	agintTaishoFlg = CStr(Request("hidTaisho"))
	agintTaishoYear = CStr(Request("Taisho_Year"))
	agintTaishoMonth = CStr(Request("Taisho_Month"))
	If CStr(agintTaishoFlg) = "0" Then
		agintTaishoDay = "01"
	Else
		agintTaishoDay = CStr(Request("Taisho_Day"))
	End If
	agstrNengetsu = CStr(agintTaishoYear & "/" & agintTaishoMonth)
	agintTaishoDate = CStr(agstrNengetsu & "/" & agintTaishoDay)
	agintTaishoTo = CStr(DateAdd("d",-1,DateAdd("m",1,agintTaishoDate)))
	agintTaishoPrevious = CStr(DateAdd("d",-1,agintTaishoDate))
	agintTaishoLast = Right(CStr(DateAdd("d",-1,DateAdd("m",1,agstrNengetsu & "/01"))),2)
	agintTaishoCount = DateDiff("d",agintTaishoDate,DateAdd("m",1,agintTaishoDate))
	agintKijunYear = CStr(Request("Kijun_Year"))
	agintKijunMonth = CStr(Request("Kijun_Month"))
	agintKijunDay = CStr(Request("Kijun_Day"))
	agintGroupCd = Request("selGroup")
	agintShiiresakiCd = Request("selShiiresaki")
	agintDaibunruiCd = Request("hidDaibunruiCd")
	agstrSyokuzaiCdFrom = Request("txtSyokuzaiCdFrom")
	agstrSyokuzaiCdTo = Request("txtSyokuzaiCdTo")
	agstrSyokuzaiName = Request("txtSyokuzaiName")
	agintGassanFlg = Request("chkGassan")
	
	Dim apintArray
	agintShiboriFlg = Request("hidShibori")
	Select Case CStr(agintShiboriFlg)
	Case "2"
		apintArray = Split(Request("txtJoken2"),",")
		agintShiboriNissu = apintArray(0)
		agintShiboriShukkasu = apintArray(1)
	Case "3"
		apintArray = Split(Request("txtJoken3"),",")
		agintShiboriNissu = apintArray(0)
		agintShiboriShukkasu = apintArray(1)
	Case "4"
		agintShokaYear = Request("Shoka_Year")
		agintShokaMonth = Request("Shoka_Month")
		agintShokaDay = Request("Shoka_Day")
		agintShiboriShokaFlg = Request("hidJoken4")
	End Select
	agintShukkaYosoku = Request("selShukkayosoku")
	agintPageShoku = Request("chkJokenPage0")
	agintPageButsu = Request("chkJokenPage1")
	apEditFlg = Request("hidEditFlg")

	if apEditFlg = "1" then
'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_Bar(1)
'☆☆☆　Satus表示　☆☆☆☆
	end if
	
	'理論在庫計算処理
	'Call asExecute_Run()
	
	'WK理論在庫ファイル作成
	if afMkWkRironZaiko(HYOJICD_RIRONZAIKO) = false then
		call asErrorHTML(agintError)
		Exit Sub
	end if
	
	xDisplayCdList = Array(HYOJICD_NYUKAYOTEI, HYOJICD_MIKENPIN_NYUKAYOTEI, HYOJICD_NYUKA, HYOJICD_SHUKKA, HYOJICD_DENNASHI, HYOJICD_JITSUZAIKO, HYOJICD_RIRONZAIKO, HYOJICD_SAI)
    For Each xDisplayCd In xDisplayCdList
		'その他のWKファイル作成
		if afMkWkData(xDisplayCd) = false then
			call asErrorHTML(agintError)
			Exit Sub
		end if
    Next
    
    '■ 理論在庫洗い替え
    '-- 全ての情報をワークテーブルに登録してから洗い替え処理を行う（差異情報登録後）
    If afUpdateRironZaiko() = False Then
        call asErrorHTML(agintError)
        Exit Sub
    End If
	
	If agintShiboriFlg = "1" Then
		'発注勧告数を割る食材のみ表示の場合、対象外のデータを理論在庫データから削除
		If afDeleteWkRironZaiko_HacchuKankokusu() = False Then
			call asErrorHTML(agintError)
			Exit Sub
		End If	
	End If	
	
	'SVFかCSVか
	if apEditFlg = "1" then
		'レポート出力
		if afOpenRpt = false then
			call asErrorHTML(agintError)
		end if
	elseif apEditFlg = "2" then
		'レポート出力
		call asSet_DownLoadFile
	end if
	
end sub


function afDeleteWkRironZaiko_HacchuKankokusu()
'************************************************************************
'*  関数名　　: function afDeleteWkRironZaiko_HacchuKankokusu() 
'*  機能概要　: WKファイル作成
'*  引数　　　: 無し
'*  戻り値　　: True:正常時、False:異常時
'*  備考　　　: 発注勧告数を割る食材の表示の場合、対象外のデータを理論在庫データから削除
'*  　　　　　: ※理論在庫データ作成時の条件となっていたため平均出荷を考慮できていなかった
'*  　　　　　: 　理論在庫データの洗い替え処理後（平均出荷を加味）に発注勧告数の絞込みを行う
'*  更新履歴　: Rev 15.12.4 新規作成  by 高木
'************************************************************************
Dim xSql
Dim xIdx
Dim xKijunIdx

	afDeleteWkRironZaiko_HacchuKankokusu = False

	xSql = ""
	xSql = xSql & " DELETE FROM SVG_物流ｾﾝﾀｰ在庫帳票_理論在庫 "
	xSql = xSql & " WHERE SVG_物流ｾﾝﾀｰ在庫帳票_理論在庫.SESSIONID = '" & agstrSessionID & "'"
	xSql = xSql & "   AND SVG_物流ｾﾝﾀｰ在庫帳票_理論在庫.作成日時 = '" & agstrSysDate & "'"
	xSql = xSql & "   AND NOT EXISTS ( "
	xSql = xSql & "         SELECT * FROM M_物流ｾﾝﾀｰ取扱商品 "
	xSql = xSql & "         WHERE M_物流ｾﾝﾀｰ取扱商品.物流ｾﾝﾀｰ仕入先CD = SVG_物流ｾﾝﾀｰ在庫帳票_理論在庫.物流ｾﾝﾀｰ仕入先CD "
	xSql = xSql & "           AND M_物流ｾﾝﾀｰ取扱商品.物流ｾﾝﾀｰCD = SVG_物流ｾﾝﾀｰ在庫帳票_理論在庫.物流ｾﾝﾀｰCD "
	xSql = xSql & "           AND M_物流ｾﾝﾀｰ取扱商品.企業CD = SVG_物流ｾﾝﾀｰ在庫帳票_理論在庫.企業CD "
	xSql = xSql & "           AND M_物流ｾﾝﾀｰ取扱商品.企業食材CD = SVG_物流ｾﾝﾀｰ在庫帳票_理論在庫.企業食材CD "
	If CLng(agintKijunDay) >= CLng(agintTaishoDay) Then
		xKijunIdx = agintKijunDay - agintTaishoDay + 1
	Else
		xKijunIdx = agintKijunDay - agintTaishoDay + agintTaishoCount + 1
	End If
	xSql = xSql & "           AND ( "
	For xIdx = xKijunIdx To agintTaishoCount
		If xIdx > xKijunIdx Then
			xSql = xSql & " OR"
		End If
		xSql = xSql & "    ISNULL(M_物流ｾﾝﾀｰ取扱商品.発注勧告数,0) > SVG_物流ｾﾝﾀｰ在庫帳票_理論在庫.理論在庫数量" & Right("0" & CStr(xIdx),2)
	Next
	xSql = xSql & " )"
	xSql = xSql & ")"

    If Not cfExecSql(xSql) Then
		call csOutputLogTxt(Err.Number,"afDeleteWkRironZaiko_HacchuKankokusu(crw.asp):" & Err.Description & "【SQL】" & xSql, "Error", agstrProcId)
		agintError = SQL_NG
		exit function
	end if
	
	afDeleteWkRironZaiko_HacchuKankokusu = True

end function


Sub asExecute_Run()
'************************************************************************
'*  関数名      : Sub asExecute_Run
'*  機能概要    : 理論在庫計算処理実行Exe起動
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : 2011/04/07 Rev 11.4.7 新規作成  by oisi
'*              : Rev 15.12.4  No.15_054 イートアンド様向け発注支援 GGP390.exeのパスを修正 by 吉村
'************************************************************************
	Dim wshShell		'オブジェクト
	Dim apstrCommand	'VBに渡す引数 [企業CD(8),物流ｾﾝﾀｰ仕入先CD(8),物流ｾﾝﾀｰCD(4)]
	
	if cint(agintComType)=cint(CON_SIIRE) then
		'仕入先ログイン時
		apstrCommand = "00000000" & RIGHT("00000000" & cstr(agintKigyoCd),8)
	else
		'企業ログイン時
		apstrCommand = RIGHT("00000000" & cstr(agintKigyoCd),8) & "00000000"
	end if
	if agintButsuCenCd = "NOSELECT" then
		apstrCommand = apstrCommand & "0000"
	else
		apstrCommand = apstrCommand & RIGHT("0000" & cstr(agintButsuCenCd),4)
	end if
	
	Set wshShell = Server.CreateObject("WScript.Shell")
	
	call wshShell.Run(SERVER_EXEPATH & "\BATCH\GGP390\GGP390.exe" & " " & apstrCommand,0,true)

	Set wshShell=Nothing

end sub


function afMkWkRironZaiko(pHyojiCd)
'************************************************************************
'*  関数名　　: function afMkWkRironZaiko() 
'*  版数　　　: 001
'*  機能概要　: WKファイル作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2011/04/07 Rev 11.4.7 新規作成  by oisi
'*          　: Rev 15.12.4 発注勧告数の絞込み条件を削除（不具合対応）  by 高木
'*            : Rev 20.8.12  No.156 イートアンド様ホールディングス化に伴う分社化対応（s-1067） by 松尾
'************************************************************************
Dim xSql
Dim xSel
Dim xIns
Dim xResult
Dim xIdx
Dim xName
Dim xTableName
Dim xSuryo
Dim xKijunIdx

	on error resume next
	
	afMkWkRironZaiko = false		'初期化
	
	'----------------------------------------------
	'　帳票表示設定を取得
	'----------------------------------------------
	select case pHyojiCd
	case HYOJICD_RIRONZAIKO
		xName = "理論在庫"
	case else
		exit function
	end select
	xTableName = "SVG_物流ｾﾝﾀｰ在庫帳票_" & xName
	
	'Select文作成
	xSel = Empty
	xSel = xSel & " SELECT "
	xSel = xSel & "		 '" & agstrSessionID & "' "
	xSel = xSel & "		,'" & agstrSysDate & "' "
	xSel = xSel & "		,M_物流ｾﾝﾀｰ取扱商品.物流ｾﾝﾀｰ仕入先CD "
	xSel = xSel & "		,M_物流ｾﾝﾀｰ取扱商品.物流ｾﾝﾀｰCD "
	xSel = xSel & "		,M_物流ｾﾝﾀｰ取扱商品.企業CD "
	xSel = xSel & "		,ISNULL(M_物流ｾﾝﾀｰ取扱商品.仕入先CD,0) "
	xSel = xSel & "		,ISNULL(M_小口仕入先商品関連付け.小口仕入先CD,0) "
	xSel = xSel & "		,M_物流ｾﾝﾀｰ取扱商品.企業食材CD "
	xSel = xSel & "		,M_物流ｾﾝﾀｰ.物流ｾﾝﾀｰ名称 "
	xSel = xSel & "		,M_仕入先.仕入先名称 "
	xSel = xSel & "		,M_小口仕入先.小口仕入先名称 "
	xSel = xSel & "		,'" & agstrNengetsu & "'"
	xSel = xSel & "		,'" & agintKijunYear & "/" & agintKijunMonth & "/" & agintKijunDay & "' 基準日 "
	xSel = xSel & "		,ISNULL(M_物流ｾﾝﾀｰ取扱商品.発注勧告数,0) AS 発注勧告数 "
	xSel = xSel & "		,ISNULL(WK_前日実在庫.数量" & Right(agintTaishoPrevious,2) & ",ISNULL(WK_前日理論在庫.数量" & Right(agintTaishoPrevious,2) & ", 0) ) AS 前日理論残 "
	xSel = xSel & "		,M_業者企業食材1.企業食材名称 + ( "
	xSel = xSel & "			CASE WHEN M_業者企業食材1.規格 IS NULL THEN '' "
	xSel = xSel & "				 WHEN M_業者企業食材1.規格 = '' THEN '' "
	xSel = xSel & "				 ELSE '【' + M_業者企業食材1.規格 + '】' "
	xSel = xSel & "			END "
	xSel = xSel & "		 ) AS 食材名 "
	xSel = xSel & "		,M_店舗発注単位.単位名称 AS 店舗発注単位 "
	xSel = xSel & "		,( "
	xSel = xSel & "			CASE WHEN M_仕入先発注単位.単位名称 IS NOT NULL "
	xSel = xSel & "				THEN M_仕入先発注単位.単位名称 "
	xSel = xSel & "				+ ( CASE WHEN M_業者企業食材2.発注入数 = 1 THEN '' "
	xSel = xSel & "					ELSE '(' + REPLACE ( CONVERT( VARCHAR , M_業者企業食材2.発注入数 ), '.00', '' ) + ')' "
	xSel = xSel & "					END ) "
	xSel = xSel & "			     WHEN M_小口仕入先発注単位.単位名称 IS NOT NULL "
	xSel = xSel & "				THEN M_小口仕入先発注単位.単位名称 "
	xSel = xSel & "				+ ( CASE WHEN M_小口仕入先商品関連付け.発注入数 = 1 THEN '' "
	xSel = xSel & "					ELSE '(' + REPLACE ( CONVERT( VARCHAR , M_小口仕入先商品関連付け.発注入数 ), '.00', '' ) + ')' "
	xSel = xSel & "					END ) "
	xSel = xSel & "				ELSE M_店舗発注単位.単位名称 "
	xSel = xSel & "				+ ( CASE WHEN M_業者企業食材1.発注入数 = 1 THEN '' "
	xSel = xSel & "					ELSE '(' + REPLACE ( CONVERT( VARCHAR , M_業者企業食材1.発注入数 ), '.00', '' ) + ')' "
	xSel = xSel & "					END ) "
	xSel = xSel & "			END "
	xSel = xSel & "		 ) AS 仕入先発注単位 "
	xSel = xSel & "		,M_単価単位.単位名称 AS 単価単位 "
	For xIdx = 0 To 30
		If xIdx + CLng(agintTaishoDay) <= CLng(agintTaishoLast) Then
			'月末日前
			xSuryo = Right("0" & CStr(xIdx + CLng(agintTaishoDay)),2)
			xSel = xSel & " ,WK_当月.数量" & xSuryo & " AS 数量" & Right("0" & (xIdx + 1),2)
		ElseIf xIdx <= CLng(agintTaishoCount) - 1 Then
			'月末日後
			xSuryo = Right("0" & CStr(xIdx + CLng(agintTaishoDay) - CLng(agintTaishoLast)),2)
			xSel = xSel & " ,WK_次月.数量" & xSuryo & " AS 数量" & Right("0" & (xIdx + 1),2)
		Else
			'対象期間外
			xSel = xSel & " ,NULL "
		End If
	Next
	xSel = xSel & "    , 1" '出力フラグ
	xSel = xSel & " FROM "
	xSel = xSel & "		M_物流ｾﾝﾀｰ取扱商品 "
	if agintGroupCd <> "NOSELECT" then
		xSel = xSel & "		INNER JOIN "
		xSel = xSel & "		(SELECT * FROM M_仕分ｸﾞﾙｰﾌﾟ設定_物流ｾﾝﾀｰ在庫 "													'Rev 11.6.30 ADD by oisi
		xSel = xSel & "		WHERE "
		xSel = xSel & "	      RIGHT('0000' + CONVERT(VARCHAR,M_仕分ｸﾞﾙｰﾌﾟ設定_物流ｾﾝﾀｰ在庫.物流ｾﾝﾀｰCD),4) "
		xSel = xSel & "	    + RIGHT('00000000' + CONVERT(VARCHAR,M_仕分ｸﾞﾙｰﾌﾟ設定_物流ｾﾝﾀｰ在庫.物流ｾﾝﾀｰ仕入先CD),8) "
		xSel = xSel & "	    + RIGHT('0000' + CONVERT(VARCHAR,M_仕分ｸﾞﾙｰﾌﾟ設定_物流ｾﾝﾀｰ在庫.仕分ｸﾞﾙｰﾌﾟCD),4) = '" & agintGroupCd & "'"
		xSel = xSel & "		) M_仕分ｸﾞﾙｰﾌﾟ設定_物流ｾﾝﾀｰ在庫 "
		xSel = xSel & "			ON  M_物流ｾﾝﾀｰ取扱商品.物流ｾﾝﾀｰ仕入先CD = M_仕分ｸﾞﾙｰﾌﾟ設定_物流ｾﾝﾀｰ在庫.物流ｾﾝﾀｰ仕入先CD "
		xSel = xSel & "			AND M_物流ｾﾝﾀｰ取扱商品.企業食材CD = M_仕分ｸﾞﾙｰﾌﾟ設定_物流ｾﾝﾀｰ在庫.食材CD "
		If Left(agintGroupCd,4) <> "0000" Then
			xSel = xSel & "			AND M_物流ｾﾝﾀｰ取扱商品.物流ｾﾝﾀｰCD = M_仕分ｸﾞﾙｰﾌﾟ設定_物流ｾﾝﾀｰ在庫.物流ｾﾝﾀｰCD "
		End If
	End If
	xSel = xSel & "		LEFT JOIN "
	xSel = xSel & "		( "
	xSel = xSel & "			SELECT * "
	xSel = xSel & "			FROM G_物流ｾﾝﾀｰ在庫F "
	xSel = xSel & "			WHERE 表示内容CD = 5 "
	xSel = xSel & "			AND	在庫年月 = '" & Left(agintTaishoPrevious,7) & "' "
	xSel = xSel & "		) WK_前日実在庫 "
	xSel = xSel & "			ON  M_物流ｾﾝﾀｰ取扱商品.物流ｾﾝﾀｰ仕入先CD = WK_前日実在庫.物流ｾﾝﾀｰ仕入先CD "
	xSel = xSel & "			AND M_物流ｾﾝﾀｰ取扱商品.物流ｾﾝﾀｰCD = WK_前日実在庫.物流ｾﾝﾀｰCD "
	xSel = xSel & "			AND M_物流ｾﾝﾀｰ取扱商品.企業CD = WK_前日実在庫.企業CD "
	'xSel = xSel & "			AND M_物流ｾﾝﾀｰ取扱商品.仕入先CD = WK_前日実在庫.仕入先CD "					'Rev 11.6.30 DEL by oisi
	'xSel = xSel & "			AND M_物流ｾﾝﾀｰ取扱商品.小口仕入先CD = WK_前日実在庫.小口仕入先CD "
	xSel = xSel & "			AND M_物流ｾﾝﾀｰ取扱商品.企業食材CD = WK_前日実在庫.企業食材CD "
	xSel = xSel & "		LEFT JOIN "
	xSel = xSel & "		( "
	xSel = xSel & "			SELECT * "
	xSel = xSel & "			FROM G_物流ｾﾝﾀｰ在庫F "
	xSel = xSel & "			WHERE 表示内容CD = 6 "
	xSel = xSel & "			AND	在庫年月 = '" & Left(agintTaishoPrevious,7) & "' "
	xSel = xSel & "		) WK_前日理論在庫 "
	xSel = xSel & "			ON  M_物流ｾﾝﾀｰ取扱商品.物流ｾﾝﾀｰ仕入先CD = WK_前日理論在庫.物流ｾﾝﾀｰ仕入先CD "
	xSel = xSel & "			AND M_物流ｾﾝﾀｰ取扱商品.物流ｾﾝﾀｰCD = WK_前日理論在庫.物流ｾﾝﾀｰCD "
	xSel = xSel & "			AND M_物流ｾﾝﾀｰ取扱商品.企業CD = WK_前日理論在庫.企業CD "
	'xSel = xSel & "			AND M_物流ｾﾝﾀｰ取扱商品.仕入先CD = WK_前日理論在庫.仕入先CD "				'Rev 11.6.30 DEL by oisi
	'xSel = xSel & "			AND M_物流ｾﾝﾀｰ取扱商品.小口仕入先CD = WK_前日理論在庫.小口仕入先CD "
	xSel = xSel & "			AND M_物流ｾﾝﾀｰ取扱商品.企業食材CD = WK_前日理論在庫.企業食材CD "
	xSel = xSel & "		LEFT JOIN "
	xSel = xSel & "		( "
	xSel = xSel & "			SELECT "
	xSel = xSel & "				 M_業者企業食材.業者CD "
	xSel = xSel & "				,M_業者企業食材.企業CD "
	xSel = xSel & "				,M_業者企業食材.企業食材CD "
	xSel = xSel & "				,M_企業食材.企業食材名称 "
	xSel = xSel & "				,M_業者企業食材.規格 "
	xSel = xSel & "				,M_業者企業食材.単価単位 "
	xSel = xSel & "				,M_業者企業食材.発注単位 "
	xSel = xSel & "				,M_業者企業食材.発注入数 "
	xSel = xSel & "				,M_業者企業食材.大分類CD "
	xSel = xSel & "			FROM "
	xSel = xSel & "				M_企業食材 "
	xSel = xSel & "			INNER JOIN "
	xSel = xSel & "				M_業者企業食材 "
	xSel = xSel & "				ON  M_企業食材.企業CD=M_業者企業食材.企業CD "
	xSel = xSel & "				AND M_企業食材.企業食材CD=M_業者企業食材.企業食材CD "
	xSel = xSel & "				AND M_企業食材.旧食材ID=M_業者企業食材.食材ID "
	xSel = xSel & "		) M_業者企業食材1 "
	xSel = xSel & "			ON  M_物流ｾﾝﾀｰ取扱商品.物流ｾﾝﾀｰ仕入先CD = M_業者企業食材1.業者CD "
	xSel = xSel & "			AND M_物流ｾﾝﾀｰ取扱商品.企業CD = M_業者企業食材1.企業CD "
	xSel = xSel & "			AND M_物流ｾﾝﾀｰ取扱商品.企業食材CD = M_業者企業食材1.企業食材CD "
	xSel = xSel & "		LEFT JOIN M_業者企業食材 M_業者企業食材2 "
	'xSel = xSel & "			ON  M_物流ｾﾝﾀｰ取扱商品.仕入先CD = M_業者企業食材2.業者CD "
	'xSel = xSel & "			AND M_物流ｾﾝﾀｰ取扱商品.企業CD = M_業者企業食材2.企業CD "
	'xSel = xSel & "			AND M_物流ｾﾝﾀｰ取扱商品.企業食材CD = M_業者企業食材2.企業食材CD "
	xSel = xSel & "			ON  M_物流ｾﾝﾀｰ取扱商品.仕入先CD = M_業者企業食材2.業者CD "					'Rev 11.6.30 REP by oisi
	xSel = xSel & "			AND M_物流ｾﾝﾀｰ取扱商品.企業CD = M_業者企業食材2.企業CD "
	xSel = xSel & "			AND M_物流ｾﾝﾀｰ取扱商品.企業食材CD = M_業者企業食材2.企業食材CD "
	xSel = xSel & "		LEFT JOIN "
	xSel = xSel & "		M_仕入先 "
	'xSel = xSel & "			ON  M_物流ｾﾝﾀｰ取扱商品.仕入先CD = M_仕入先.仕入先CD "
	xSel = xSel & "			ON  M_物流ｾﾝﾀｰ取扱商品.仕入先CD = M_仕入先.仕入先CD "						'Rev 11.6.30 REP by oisi
	xSel = xSel & "		LEFT JOIN "
	xSel = xSel & "		M_物流ｾﾝﾀｰ "
	xSel = xSel & "			ON  M_物流ｾﾝﾀｰ取扱商品.物流ｾﾝﾀｰ仕入先CD = M_物流ｾﾝﾀｰ.仕入先CD "
	xSel = xSel & "			AND M_物流ｾﾝﾀｰ取扱商品.物流ｾﾝﾀｰCD = M_物流ｾﾝﾀｰ.物流ｾﾝﾀｰCD "
	xSel = xSel & "		LEFT JOIN "
	xSel = xSel & "		M_単位 M_単価単位 "
	xSel = xSel & "			ON  M_業者企業食材1.単価単位 = M_単価単位.単位CD "
	xSel = xSel & "		LEFT JOIN "
	xSel = xSel & "		M_単位 M_店舗発注単位 "
	xSel = xSel & "			ON  M_業者企業食材1.発注単位 = M_店舗発注単位.単位CD "
	xSel = xSel & "		LEFT JOIN "
	xSel = xSel & "		M_単位 M_仕入先発注単位 "
	xSel = xSel & "			ON  M_業者企業食材2.発注単位 = M_仕入先発注単位.単位CD "
	xSel = xSel & "		LEFT JOIN "
	xSel = xSel & "		M_小口仕入先商品関連付け "
	'xSel = xSel & "			ON  M_物流ｾﾝﾀｰ取扱商品.小口仕入先CD = M_小口仕入先商品関連付け.小口仕入先CD "
	'xSel = xSel & "			AND M_物流ｾﾝﾀｰ取扱商品.企業CD = M_小口仕入先商品関連付け.企業CD "
	'xSel = xSel & "			AND M_物流ｾﾝﾀｰ取扱商品.企業食材CD = M_小口仕入先商品関連付け.企業食材CD "
	xSel = xSel & "			ON  M_物流ｾﾝﾀｰ取扱商品.仕入先CD = 0 "										'Rev 11.6.30 REP by oisi
	xSel = xSel & "			AND M_物流ｾﾝﾀｰ取扱商品.企業CD = M_小口仕入先商品関連付け.企業CD "
	xSel = xSel & "			AND M_物流ｾﾝﾀｰ取扱商品.企業食材CD = M_小口仕入先商品関連付け.企業食材CD "
	xSel = xSel & "		LEFT JOIN "
	xSel = xSel & "		M_小口仕入先 "
	'xSel = xSel & "			ON  M_物流ｾﾝﾀｰ取扱商品.小口仕入先CD = M_小口仕入先.小口仕入先CD "
	'xSel = xSel & "			AND M_物流ｾﾝﾀｰ取扱商品.企業CD = M_小口仕入先.企業CD "
	xSel = xSel & "			ON  M_小口仕入先商品関連付け.小口仕入先CD = M_小口仕入先.小口仕入先CD "			'Rev 11.6.30 REP by oisi
	xSel = xSel & "			AND M_小口仕入先商品関連付け.企業CD = M_小口仕入先.企業CD "
	xSel = xSel & "		LEFT JOIN "
	xSel = xSel & "		M_単位 M_小口仕入先発注単位 "
	xSel = xSel & "			ON  M_小口仕入先商品関連付け.発注単位 = M_小口仕入先発注単位.単位CD "
	xSel = xSel & "		INNER JOIN "
	xSel = xSel & "		(SELECT "
	xSel = xSel & "			 M_物流ｾﾝﾀｰ.物流ｾﾝﾀｰCD "
	xSel = xSel & "			,M_物流ｾﾝﾀｰ.仕入先CD "
	xSel = xSel & "		FROM M_物流ｾﾝﾀｰ営業所店舗関連 "
	xSel = xSel & "		LEFT JOIN M_物流ｾﾝﾀｰ "
	xSel = xSel & "			ON  M_物流ｾﾝﾀｰ営業所店舗関連.物流ｾﾝﾀｰCD = M_物流ｾﾝﾀｰ.物流ｾﾝﾀｰCD "
	xSel = xSel & "			AND M_物流ｾﾝﾀｰ営業所店舗関連.仕入先CD = M_物流ｾﾝﾀｰ.仕入先CD "
	xSel = xSel & "		WHERE (1=1) "
 	if cint(agintComType)=cint(CON_SIIRE) then
		'仕入先ログイン時
		xSel = xSel & " AND M_物流ｾﾝﾀｰ営業所店舗関連.仕入先CD = " & Session("WK_ComCD")
		'営業所選択ありの場合
		'if agintEigyoshoCd <> 0 then
		'	xSel = xSel & " AND 営業所CD=" & agintEigyoshoCd
	 	'end if
 	else
		'企業ログイン時
		If Session("WK_ComCD") = P_CON_BUTSURYU_KIGYO_CODE Then
			xSel = xSel & " AND M_物流ｾﾝﾀｰ営業所店舗関連.企業CD IN (SELECT DISTINCT 新企業CD "
			xSel = xSel & "                                           FROM MNT_物流ｾﾝﾀｰ利用企業CD切替 WITH(NOLOCK) "
			xSel = xSel & "                                        ) "
		Else
			xSel = xSel & " AND M_物流ｾﾝﾀｰ営業所店舗関連.企業CD = " & Session("WK_ComCD")
		End If
	end if
	xSel = xSel & "			GROUP BY "
	xSel = xSel & "				M_物流ｾﾝﾀｰ.物流ｾﾝﾀｰCD, "
	xSel = xSel & "				M_物流ｾﾝﾀｰ.仕入先CD "
	xSel = xSel & "		) 物流ｾﾝﾀｰ "
	xSel = xSel & "		ON  M_物流ｾﾝﾀｰ取扱商品.物流ｾﾝﾀｰCD = 物流ｾﾝﾀｰ.物流ｾﾝﾀｰCD "
	xSel = xSel & "		AND M_物流ｾﾝﾀｰ取扱商品.物流ｾﾝﾀｰ仕入先CD = 物流ｾﾝﾀｰ.仕入先CD "
	xSel = xSel & "		LEFT JOIN "
	xSel = xSel & "		( "
	xSel = xSel & "			SELECT * "
	xSel = xSel & "			FROM G_物流ｾﾝﾀｰ在庫F "
	xSel = xSel & "			WHERE G_物流ｾﾝﾀｰ在庫F.在庫年月 = '" & agstrNengetsu & "' "
	xSel = xSel & "			  AND G_物流ｾﾝﾀｰ在庫F.表示内容CD = 6 "
	xSel = xSel & "		) WK_当月 "
	xSel = xSel & "			 ON M_物流ｾﾝﾀｰ取扱商品.物流ｾﾝﾀｰ仕入先CD = WK_当月.物流ｾﾝﾀｰ仕入先CD "
	xSel = xSel & "			AND M_物流ｾﾝﾀｰ取扱商品.物流ｾﾝﾀｰCD = WK_当月.物流ｾﾝﾀｰCD "
	xSel = xSel & "			AND M_物流ｾﾝﾀｰ取扱商品.企業CD = WK_当月.企業CD "
	xSel = xSel & "			AND M_物流ｾﾝﾀｰ取扱商品.企業食材CD = WK_当月.企業食材CD "
	If agintTaishoDay <> "01" Then
		xSel = xSel & "		LEFT JOIN "
		xSel = xSel & "		( "
		xSel = xSel & "			SELECT * "
		xSel = xSel & "			FROM G_物流ｾﾝﾀｰ在庫F "
		xSel = xSel & "			WHERE G_物流ｾﾝﾀｰ在庫F.在庫年月 = '" & Left(CStr(DateAdd("m",1,agintTaishoDate)),7) & "' "
		xSel = xSel & "			  AND G_物流ｾﾝﾀｰ在庫F.表示内容CD = 6 "
		xSel = xSel & "		) WK_次月 "
		xSel = xSel & "			 ON M_物流ｾﾝﾀｰ取扱商品.物流ｾﾝﾀｰ仕入先CD = WK_次月.物流ｾﾝﾀｰ仕入先CD "
		xSel = xSel & "			AND M_物流ｾﾝﾀｰ取扱商品.物流ｾﾝﾀｰCD = WK_次月.物流ｾﾝﾀｰCD "
		xSel = xSel & "			AND M_物流ｾﾝﾀｰ取扱商品.企業CD = WK_次月.企業CD "
		xSel = xSel & "			AND M_物流ｾﾝﾀｰ取扱商品.企業食材CD = WK_次月.企業食材CD "
	End If
	'Where
	xSel = xSel & "	WHERE "
	xSel = xSel & "		( WK_当月.企業CD IS NOT NULL "
	If agintTaishoDay <> "01" Then
		xSel = xSel & " OR WK_次月.企業CD IS NOT NULL "
	End If
	xSel = xSel & "		) "
	if agintButsuCenCd <> "NOSELECT" then
		xSel = xSel & "	AND ( RIGHT('0000' + CONVERT(VARCHAR,M_物流ｾﾝﾀｰ取扱商品.物流ｾﾝﾀｰCD),4) "
		xSel = xSel & "	    + RIGHT('00000000' + CONVERT(VARCHAR,M_物流ｾﾝﾀｰ取扱商品.物流ｾﾝﾀｰ仕入先CD),8) "
		xSel = xSel & "		) IN (" & agintButsuCenCd & ") "
	end if
	'if agintGroupCd <> "NOSELECT" then
	'	xSel = xSel & "	AND ( "
	'	If Left(agintGroupCd,4) <> "0000" Then
	'		xSel = xSel & "	      RIGHT('0000' + CONVERT(VARCHAR,M_仕分ｸﾞﾙｰﾌﾟ設定_物流ｾﾝﾀｰ在庫.物流ｾﾝﾀｰCD),4) "
	'	Else
	'		xSel = xSel & "	      '0000' "
	'	End If
	'	xSel = xSel & "	    + RIGHT('00000000' + CONVERT(VARCHAR,M_仕分ｸﾞﾙｰﾌﾟ設定_物流ｾﾝﾀｰ在庫.物流ｾﾝﾀｰ仕入先CD),8) "
	'	xSel = xSel & "	    + RIGHT('0000' + CONVERT(VARCHAR,M_仕分ｸﾞﾙｰﾌﾟ設定_物流ｾﾝﾀｰ在庫.仕分ｸﾞﾙｰﾌﾟCD),4) = '" & agintGroupCd & "') "
	'end if
	if left(agintShiiresakiCd,1) = "0" then
		xSel = xSel & "	AND M_物流ｾﾝﾀｰ取扱商品.仕入先CD = " & int(right(agintShiiresakiCd,8))
	elseif  left(agintShiiresakiCd,1) = "1" then
		xSel = xSel & "	AND M_小口仕入先商品関連付け.小口仕入先CD = " & int(right(agintShiiresakiCd,8))
	end if
	if agintDaibunruiCd <> "0" and agintDaibunruiCd <> Empty and agintDaibunruiCd <> "NOSELECT" then
		xSel = xSel & "	AND M_業者企業食材1.大分類CD IN ( " & agintDaibunruiCd & " ) "
	end if
	if agstrSyokuzaiCdFrom <> Empty then
		xSel = xSel & "	AND M_業者企業食材1.企業食材CD >= '" & agstrSyokuzaiCdFrom & "' "
	end if
	if agstrSyokuzaiCdTo <> Empty then
		xSel = xSel & "	AND M_業者企業食材1.企業食材CD <= '" & agstrSyokuzaiCdTo & "' "
	end if
	if agstrSyokuzaiName <> Empty then
		xSel = xSel & "	AND M_業者企業食材1.企業食材名称 LIKE '%" & agstrSyokuzaiName & "%' "
	end if
	
	Dim cntRiron
	Dim tblRiron()
	Dim retRiron
	retRiron = cfMkArraySearchData(xSel,cntRiron,tblRiron,false)
	select case retRiron
	case SQL_NG
	'ｴﾗｰ
		agintError = SQL_NG
		call csOutputLogTxt(Err.Number,"afMkWkRironZaiko(kensaku.asp):" & Err.Description & "【SQL】" & xSel, "Error", "ggr380")
		exit function
	case SQL_DATA_NONE
	'検索ﾃﾞｰﾀ無し
		agintError = SQL_DATA_NONE
		exit function
	case SQL_SUCCESS
	end select
	
	'Insert文作成
	xIns = Empty
	xIns = xIns & " INSERT INTO "
	xIns = xIns & "		" & xTableName
	xIns = xIns & "		(SESSIONID " 
	xIns = xIns & "		,作成日時 "
	xIns = xIns & "		,物流ｾﾝﾀｰ仕入先CD "
	xIns = xIns & "		,物流ｾﾝﾀｰCD "
	xIns = xIns & "		,企業CD "
	xIns = xIns & "		,仕入先CD "
	xIns = xIns & "		,小口仕入先CD "
	xIns = xIns & "		,企業食材CD "
	xIns = xIns & "		,物流ｾﾝﾀｰ名称 "
	xIns = xIns & "		,仕入先名称 "
	xIns = xIns & "		,小口仕入先名称 "
	xIns = xIns & "		,在庫年月 "
	xIns = xIns & "		,基準日 "
	xIns = xIns & "		,発注勧告数 "
	xIns = xIns & "		,前月理論残 "
	xIns = xIns & "		,食材名 "
	xIns = xIns & "		,店舗発注単位 "
	xIns = xIns & "		,仕入先発注単位 "
	xIns = xIns & "		,単価単位 "
	for xIdx = 0 to 30
		xIns = xIns & " ," & xName & "数量" & right("0" & (xIdx + 1),2)
	next
	xIns = xIns & "		,出力ﾌﾗｸﾞ"
	xIns = xIns & "		) "
	
	xSql = xIns & xSel
	
	objconn.commandTimeOut=60
	objconn.execute xSql

	if err<>0 then
		call csOutputLogTxt(Err.Number,"afMkWkRironZaiko(crw.asp):" & Err.Description & "【SQL】" & xSql, "Error", agstrProcId)
		agintError = SQL_NG
		exit function
	end if
	
	if apEditFlg = "1" then
'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_Bar(1)
'☆☆☆　Satus表示　☆☆☆☆
	end if

	'メモ取得
	'xSql = Empty
	'xSql = xSql & " SELECT "
    'xSql = xSql & "		 G_物流ｾﾝﾀｰ在庫F.物流ｾﾝﾀｰ仕入先CD "
    'xSql = xSql & "		,G_物流ｾﾝﾀｰ在庫F.物流ｾﾝﾀｰCD "
    'xSql = xSql & "		,G_物流ｾﾝﾀｰ在庫F.企業CD "
    'xSql = xSql & "		,M_物流ｾﾝﾀｰ取扱商品.仕入先CD "
    'xSql = xSql & "		,G_物流ｾﾝﾀｰ在庫F.企業食材CD "
    'xSql = xSql & "		,M_物流ｾﾝﾀｰ取扱商品.ﾒﾓ AS 商品ﾒﾓ "
    'xSql = xSql & "		,G_物流ｾﾝﾀｰ在庫入力F.対象年月日 "
    'xSql = xSql & "		,G_物流ｾﾝﾀｰ在庫入力F.ﾒﾓ AS 入力ﾒﾓ "
	'xSql = xSql & " FROM "
	'xSql = xSql & "		G_物流ｾﾝﾀｰ在庫F "
	'xSql = xSql & "		INNER JOIN "
	'xSql = xSql & "		M_物流ｾﾝﾀｰ取扱商品 "
	'xSql = xSql & "			ON  G_物流ｾﾝﾀｰ在庫F.物流ｾﾝﾀｰ仕入先CD = M_物流ｾﾝﾀｰ取扱商品.物流ｾﾝﾀｰ仕入先CD "
	'xSql = xSql & "			AND G_物流ｾﾝﾀｰ在庫F.物流ｾﾝﾀｰCD = M_物流ｾﾝﾀｰ取扱商品.物流ｾﾝﾀｰCD "
	'xSql = xSql & "			AND G_物流ｾﾝﾀｰ在庫F.企業CD = M_物流ｾﾝﾀｰ取扱商品.企業CD "
	'xSql = xSql & "			AND G_物流ｾﾝﾀｰ在庫F.企業食材CD = M_物流ｾﾝﾀｰ取扱商品.企業食材CD "
	'xSql = xSql & "		LEFT JOIN "
	'xSql = xSql & "		G_物流ｾﾝﾀｰ在庫入力F "
	'xSql = xSql & "			ON  G_物流ｾﾝﾀｰ在庫F.物流ｾﾝﾀｰ仕入先CD = G_物流ｾﾝﾀｰ在庫入力F.物流ｾﾝﾀｰ仕入先CD "
	'xSql = xSql & "			AND G_物流ｾﾝﾀｰ在庫F.物流ｾﾝﾀｰCD = G_物流ｾﾝﾀｰ在庫入力F.物流ｾﾝﾀｰCD "
	'xSql = xSql & "			AND G_物流ｾﾝﾀｰ在庫F.企業CD = G_物流ｾﾝﾀｰ在庫入力F.企業CD "
	'xSql = xSql & "			AND G_物流ｾﾝﾀｰ在庫F.仕入先CD = G_物流ｾﾝﾀｰ在庫入力F.仕入先CD "
	'xSql = xSql & "			AND G_物流ｾﾝﾀｰ在庫F.小口仕入先CD = G_物流ｾﾝﾀｰ在庫入力F.小口仕入先CD "
	'xSql = xSql & "			AND G_物流ｾﾝﾀｰ在庫F.企業食材CD = G_物流ｾﾝﾀｰ在庫入力F.企業食材CD "
	'xSql = xSql & "			AND G_物流ｾﾝﾀｰ在庫F.在庫年月 = G_物流ｾﾝﾀｰ在庫入力F.対象年月 "
	'xSql = xSql & "	WHERE "
	'xSql = xSql & "			G_物流ｾﾝﾀｰ在庫F.表示内容CD = " & pHyojiCd
	'xSql = xSql & "		AND G_物流ｾﾝﾀｰ在庫F.在庫年月 >= '" & agstrNengetsu & "'"
	'xSql = xSql & "		AND G_物流ｾﾝﾀｰ在庫F.在庫年月 <= '" & Left(CStr(DateAdd("m",1,agintTaishoDate)),7) & "'"
	'xSql = xSql & "		AND G_物流ｾﾝﾀｰ在庫入力F.ﾒﾓ IS NOT NULL "
	'xSql = xSql & "		AND G_物流ｾﾝﾀｰ在庫入力F.ﾒﾓ <> '' "
	'xSql = xSql & "		AND G_物流ｾﾝﾀｰ在庫入力F.対象年月日 >= '" & agintTaishoDate & "'"
	'xSql = xSql & "		AND G_物流ｾﾝﾀｰ在庫入力F.対象年月日 < '" & CStr(DateAdd("m",1,agintTaishoDate)) &"'"
	'xSql = xSql & "	ORDER BY "
    'xSql = xSql & "		 G_物流ｾﾝﾀｰ在庫F.物流ｾﾝﾀｰ仕入先CD "
    'xSql = xSql & "		,G_物流ｾﾝﾀｰ在庫F.物流ｾﾝﾀｰCD "
    'xSql = xSql & "		,G_物流ｾﾝﾀｰ在庫F.企業CD "
    'xSql = xSql & "		,G_物流ｾﾝﾀｰ在庫F.仕入先CD "
    'xSql = xSql & "		,G_物流ｾﾝﾀｰ在庫F.企業食材CD "
	'xSql = xSql & "		,G_物流ｾﾝﾀｰ在庫入力F.対象年月日 "
	
	xSql = Empty
	xSql = xSql & " SELECT "
    xSql = xSql & "		 SVG_物流ｾﾝﾀｰ在庫帳票_理論在庫.物流ｾﾝﾀｰ仕入先CD "
    xSql = xSql & "		,SVG_物流ｾﾝﾀｰ在庫帳票_理論在庫.物流ｾﾝﾀｰCD "
    xSql = xSql & "		,SVG_物流ｾﾝﾀｰ在庫帳票_理論在庫.企業CD "
    xSql = xSql & "		,SVG_物流ｾﾝﾀｰ在庫帳票_理論在庫.仕入先CD "
    xSql = xSql & "		,SVG_物流ｾﾝﾀｰ在庫帳票_理論在庫.企業食材CD "
    xSql = xSql & "		,M_物流ｾﾝﾀｰ取扱商品.ﾒﾓ AS 商品ﾒﾓ "
    xSql = xSql & "		,G_物流ｾﾝﾀｰ在庫入力F.対象年月日 "
    xSql = xSql & "		,G_物流ｾﾝﾀｰ在庫入力F.ﾒﾓ AS 入力ﾒﾓ "
	xSql = xSql & " FROM "
	xSql = xSql & "		SVG_物流ｾﾝﾀｰ在庫帳票_理論在庫 "
	xSql = xSql & "		INNER JOIN "
	xSql = xSql & "		M_物流ｾﾝﾀｰ取扱商品 "
	xSql = xSql & "			ON  SVG_物流ｾﾝﾀｰ在庫帳票_理論在庫.物流ｾﾝﾀｰ仕入先CD = M_物流ｾﾝﾀｰ取扱商品.物流ｾﾝﾀｰ仕入先CD "
	xSql = xSql & "			AND SVG_物流ｾﾝﾀｰ在庫帳票_理論在庫.物流ｾﾝﾀｰCD = M_物流ｾﾝﾀｰ取扱商品.物流ｾﾝﾀｰCD "
	xSql = xSql & "			AND SVG_物流ｾﾝﾀｰ在庫帳票_理論在庫.企業CD = M_物流ｾﾝﾀｰ取扱商品.企業CD "
	xSql = xSql & "			AND SVG_物流ｾﾝﾀｰ在庫帳票_理論在庫.企業食材CD = M_物流ｾﾝﾀｰ取扱商品.企業食材CD "
	xSql = xSql & "		LEFT JOIN "
	xSql = xSql & "		G_物流ｾﾝﾀｰ在庫入力F "
	xSql = xSql & "			ON  SVG_物流ｾﾝﾀｰ在庫帳票_理論在庫.物流ｾﾝﾀｰ仕入先CD = G_物流ｾﾝﾀｰ在庫入力F.物流ｾﾝﾀｰ仕入先CD "
	xSql = xSql & "			AND SVG_物流ｾﾝﾀｰ在庫帳票_理論在庫.物流ｾﾝﾀｰCD = G_物流ｾﾝﾀｰ在庫入力F.物流ｾﾝﾀｰCD "
	xSql = xSql & "			AND SVG_物流ｾﾝﾀｰ在庫帳票_理論在庫.企業CD = G_物流ｾﾝﾀｰ在庫入力F.企業CD "
	xSql = xSql & "			AND SVG_物流ｾﾝﾀｰ在庫帳票_理論在庫.企業食材CD = G_物流ｾﾝﾀｰ在庫入力F.企業食材CD "
	xSql = xSql & "			AND G_物流ｾﾝﾀｰ在庫入力F.対象年月日 >= '" & agintTaishoDate & "'"
	xSql = xSql & "			AND G_物流ｾﾝﾀｰ在庫入力F.対象年月日 < '" & CStr(DateAdd("m",1,agintTaishoDate)) &"'"
	xSql = xSql & "	WHERE "
	xSql = xSql & "		( ( M_物流ｾﾝﾀｰ取扱商品.ﾒﾓ  <> '' ) "
	xSql = xSql & "		OR ( G_物流ｾﾝﾀｰ在庫入力F.ﾒﾓ <> '' "
	xSql = xSql & "		AND G_物流ｾﾝﾀｰ在庫入力F.ﾒﾓ IS NOT NULL ) ) "
	xSql = xSql & "		AND SVG_物流ｾﾝﾀｰ在庫帳票_理論在庫.SESSIONID = '" & agstrSessionID & "'"
	xSql = xSql & "		AND SVG_物流ｾﾝﾀｰ在庫帳票_理論在庫.作成日時 = '" & agstrSysDate &"'"
	xSql = xSql & "	ORDER BY "
    xSql = xSql & "		 SVG_物流ｾﾝﾀｰ在庫帳票_理論在庫.物流ｾﾝﾀｰ仕入先CD "
    xSql = xSql & "		,SVG_物流ｾﾝﾀｰ在庫帳票_理論在庫.物流ｾﾝﾀｰCD "
    xSql = xSql & "		,SVG_物流ｾﾝﾀｰ在庫帳票_理論在庫.企業CD "
    xSql = xSql & "		,SVG_物流ｾﾝﾀｰ在庫帳票_理論在庫.仕入先CD "
    xSql = xSql & "		,SVG_物流ｾﾝﾀｰ在庫帳票_理論在庫.企業食材CD "
	xSql = xSql & "		,G_物流ｾﾝﾀｰ在庫入力F.対象年月日 "
	
	Dim cntMemo
	Dim tblMemo()
	Dim retMemo
	retMemo = cfMkArraySearchData(xSql,cntMemo,tblMemo,false)
	select case retMemo
	case SQL_NG
	'ｴﾗｰ
		agintError = SQL_NG
		call csOutputLogTxt(Err.Number,"afMkWkRironZaiko(kensaku.asp):" & Err.Description & "【SQL】" & xSql, "Error", "ggr380")
		exit function
	case SQL_DATA_NONE
	'検索ﾃﾞｰﾀ無し
		afMkWkRironZaiko = true		'戻り値ｾｯﾄ
		exit function
	case SQL_SUCCESS
	end select
	
	'メモ更新
	Dim sqlMemo
	Dim oldKey
	Dim newKey
	
	newKey = tblMemo(0,0) & tblMemo(1,0) & tblMemo(2,0) & tblMemo(3,0) & tblMemo(4,0)
	for xIdx = 0 to ubound(tblMemo,2)
		sqlMemo = Empty
		if tblMemo(5,xIdx) <> Empty then
			sqlMemo = tblMemo(5,xIdx) & sqlMemo & vbcrlf
		end if
		do
			if trim(tblMemo(7,xIdx)) <> "" then
				if lenB(sqlMemo & int(right(tblMemo(6,xIdx),2)) & "日:" & trim(tblMemo(7,xIdx)) & vbcrlf) <= 300 then
					sqlMemo = sqlMemo & int(right(tblMemo(6,xIdx),2)) & "日:" & trim(tblMemo(7,xIdx)) & vbcrlf
				else
					sqlMemo = sqlMemo & space((300 - lenB(sqlMemo))/2)
				end if
			end if
			if xIdx < ubound(tblMemo,2) then
				oldKey = newKey
				newKey = tblMemo(0,xIdx + 1) & tblMemo(1,xIdx + 1) & tblMemo(2,xIdx + 1) & tblMemo(3,xIdx + 1) & tblMemo(4,xIdx + 1)
			else
				oldKey = newKey
				newKey = Empty
				xIdx = xIdx + 1
				exit do
			end if
			xIdx = xIdx + 1
		loop while oldKey = newKey
		
		'1コ戻す
		xIdx = xIdx - 1
		'メモ更新
		xSql = Empty
		xSql = xSql & " UPDATE "
		xSql = xSql & "		" & xTableName
		xSql = xSql & " SET ﾒﾓ = '" & sqlMemo & "'"
		xSql = xSql & " WHERE "
		xSql = xSql & "			SESSIONID = '" & agstrSessionID & "' "
		xSql = xSql & "		AND 作成日時 = '" & agstrSysDate & "'"
		xSql = xSql & "		AND 物流ｾﾝﾀｰ仕入先CD = " & tblMemo(0,xIdx)
		xSql = xSql & "		AND 物流ｾﾝﾀｰCD = " & tblMemo(1,xIdx)
		xSql = xSql & "		AND 企業CD = " & tblMemo(2,xIdx)
		xSql = xSql & "		AND 仕入先CD = " & tblMemo(3,xIdx)
		xSql = xSql & "		AND 企業食材CD = '" & tblMemo(4,xIdx) & "'"
		
		objconn.commandTimeOut=60

		objconn.execute xSql
	next
	
	if apEditFlg = "1" then
'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_Bar(1)
'☆☆☆　Satus表示　☆☆☆☆
	end if
	
	afMkWkRironZaiko = true		'戻り値ｾｯﾄ

end function


function afMkWkData(ByVal vDisplayCd)
'************************************************************************
'*  関数名      : function afMkWkData
'*  機能概要    : WKファイル作成
'*  引数        : ByVal vDisplayCd : 表示内容CD(1,9,2,3,4,5,6,7)
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : 2011/04/07 Rev 11.4.7 新規作成  by oisi
'*              : Rev 15.12.4  No.15_054 イートアンド様向け発注支援 平均出荷数算出の対象期間を『過去2週間』⇒『過去１か月間』に変更 by 吉村
'*              : Rev 15.12.4  理論在庫洗い替え処理の修正 by 高木
'*              :               - 未来日の伝なし出荷数が考慮できていない不具合対応（理論在庫洗い替え処理のタイミングを変更）
'*              :               - 入荷予定数を理論在庫数に加味する改修の不備対応
'*              : Rev 16.7.13  No.16_029 検品後の入庫予定数反映制御（#587） 理論在庫の算出方法修正 by 吉村
'************************************************************************
Dim xSql
Dim xResult
Dim xIdx
Dim xName
Dim xTableName
Dim xSqlSelect
Dim xSqlFrom
Dim xSqlJoin
Dim xSqlWhere
Dim xSqlGroup
Dim xSqlOrder
Dim xSuryo
Dim xDays

	on error resume next
	
	afMkWkData = false		'初期化
	
	'----------------------------------------------
	'　帳票表示設定を取得
	'----------------------------------------------
	select case vDisplayCd
	case HYOJICD_NYUKAYOTEI
		xName = "入荷予定"
	case HYOJICD_MIKENPIN_NYUKAYOTEI
		xName = "未検品入荷予定"
	case HYOJICD_NYUKA
		xName = "入荷"
	case HYOJICD_SHUKKA
		xName = "出荷"
	case HYOJICD_DENNASHI
		xName = "伝なし他"
	case HYOJICD_JITSUZAIKO
		xName = "実在庫"
	case HYOJICD_SAI
		xName = "差異"
	case else
		afMkWkData = true		'戻り値ｾｯﾄ
		exit function
	end select
	xTableName = "SVG_物流ｾﾝﾀｰ在庫帳票_" & xName
	
	xSql = Empty
	xSql = xSql & " INSERT INTO " & xTableName & " ( "
	xSql = xSql & "		 SESSIONID "
	xSql = xSql & "		,作成日時 "
	xSql = xSql & "		,物流ｾﾝﾀｰ仕入先CD "
	xSql = xSql & "		,物流ｾﾝﾀｰCD "
	xSql = xSql & "		,企業CD "
	xSql = xSql & "		,仕入先CD "
	xSql = xSql & "		,小口仕入先CD "
	xSql = xSql & "		,企業食材CD "
	for xIdx = 0 to 30
		xSql = xSql & "	," & xName & "数量" & right("00" & (xIdx + 1),2)
	next
	xSql = xSql & "	) "
	xSql = xSql & "	SELECT "
	xSql = xSql & "		'" & agstrSessionID & "'"
	xSql = xSql & "		,'" & agstrSysDate & "'"
	xSql = xSql & "		,SVG_物流ｾﾝﾀｰ在庫帳票_理論在庫.物流ｾﾝﾀｰ仕入先CD "
	xSql = xSql & "		,SVG_物流ｾﾝﾀｰ在庫帳票_理論在庫.物流ｾﾝﾀｰCD "
	xSql = xSql & "		,SVG_物流ｾﾝﾀｰ在庫帳票_理論在庫.企業CD "
	xSql = xSql & "		,SVG_物流ｾﾝﾀｰ在庫帳票_理論在庫.仕入先CD "
	xSql = xSql & "		,SVG_物流ｾﾝﾀｰ在庫帳票_理論在庫.小口仕入先CD "
	xSql = xSql & "		,SVG_物流ｾﾝﾀｰ在庫帳票_理論在庫.企業食材CD "
	For xIdx = 0 To 30
		If xIdx + CLng(agintTaishoDay) <= CLng(agintTaishoLast) Then
			'月末日前
			xSuryo = Right("0" & CStr(xIdx + CLng(agintTaishoDay)),2)
			if vDisplayCd = HYOJICD_SHUKKA Or vDisplayCd = HYOJICD_DENNASHI then
				xSql = xSql & " ,-SUM(WK_当月.数量" & xSuryo & ") "
			Else
				xSql = xSql & " ,SUM(WK_当月.数量" & xSuryo & ") "
			End If
		ElseIf xIdx <= CLng(agintTaishoCount) - 1 Then
			'月末日後
			xSuryo = Right("0" & CStr(xIdx + CLng(agintTaishoDay) - CLng(agintTaishoLast)),2)
			if vDisplayCd = HYOJICD_SHUKKA Or vDisplayCd = HYOJICD_DENNASHI then
				xSql = xSql & " ,-SUM(WK_次月.数量" & xSuryo & ") "
			Else
				xSql = xSql & " ,SUM(WK_次月.数量" & xSuryo & ") "
			End If
		Else
			'対象期間外
			xSql = xSql & " ,NULL "
		End If
	Next
	xSql = xSql & "	FROM "
	xSql = xSql & "		SVG_物流ｾﾝﾀｰ在庫帳票_理論在庫 "
	xSql = xSql & "		LEFT JOIN "
	xSql = xSql & "		( "
	xSql = xSql & "		SELECT "
	xSql = xSql & "		 物流ｾﾝﾀｰ仕入先CD "
	xSql = xSql & "		,物流ｾﾝﾀｰCD "
	xSql = xSql & "		,企業CD "
	xSql = xSql & "		,仕入先CD "
	xSql = xSql & "		,小口仕入先CD "
	xSql = xSql & "		,企業食材CD "
	For xIdx = 0 To 30
		xSql = xSql & " ,SUM(数量" & Right("0" & (xIdx + 1),2) & ") AS 数量" & Right("0" & (xIdx + 1),2)
	Next
	xSql = xSql & "	 FROM G_物流ｾﾝﾀｰ在庫F "
	xSql = xSql & "	WHERE G_物流ｾﾝﾀｰ在庫F.在庫年月 = '" & agstrNengetsu & "' "
	If vDisplayCd = HYOJICD_NYUKA Then
		'入荷=入荷+伝なし入庫
		xSql = xSql & "		  AND G_物流ｾﾝﾀｰ在庫F.表示内容CD IN (2,8) "										'Rev 11.6.30 ADD by oisi
	Else
		xSql = xSql & "		  AND G_物流ｾﾝﾀｰ在庫F.表示内容CD = " & vDisplayCd
	End If
	xSql = xSql & " GROUP BY "	
	xSql = xSql & "		 物流ｾﾝﾀｰ仕入先CD "
	xSql = xSql & "		,物流ｾﾝﾀｰCD "
	xSql = xSql & "		,企業CD "
	xSql = xSql & "		,仕入先CD "
	xSql = xSql & "		,小口仕入先CD "
	xSql = xSql & "		,企業食材CD "
	xSql = xSql & "		) WK_当月 "
	xSql = xSql & "			 ON SVG_物流ｾﾝﾀｰ在庫帳票_理論在庫.物流ｾﾝﾀｰ仕入先CD = WK_当月.物流ｾﾝﾀｰ仕入先CD "
	xSql = xSql & "			AND SVG_物流ｾﾝﾀｰ在庫帳票_理論在庫.物流ｾﾝﾀｰCD = WK_当月.物流ｾﾝﾀｰCD "
	xSql = xSql & "			AND SVG_物流ｾﾝﾀｰ在庫帳票_理論在庫.企業CD = WK_当月.企業CD "
	xSql = xSql & "			AND SVG_物流ｾﾝﾀｰ在庫帳票_理論在庫.企業食材CD = WK_当月.企業食材CD "
	If agintTaishoDay <> "01" Then
		xSql = xSql & "		LEFT JOIN "
		xSql = xSql & "		( "
		xSql = xSql & "		SELECT "
		xSql = xSql & "		 物流ｾﾝﾀｰ仕入先CD "
		xSql = xSql & "		,物流ｾﾝﾀｰCD "
		xSql = xSql & "		,企業CD "
		xSql = xSql & "		,仕入先CD "
		xSql = xSql & "		,小口仕入先CD "
		xSql = xSql & "		,企業食材CD "
		For xIdx = 0 To 30
			xSql = xSql & " ,SUM(数量" & Right("0" & (xIdx + 1),2) & ") AS 数量" & Right("0" & (xIdx + 1),2)
		Next
		xSql = xSql & "	 FROM G_物流ｾﾝﾀｰ在庫F "
		xSql = xSql & "	WHERE G_物流ｾﾝﾀｰ在庫F.在庫年月 = '" & Left(DateAdd("m",1,agintTaishoDate),7) & "' "
		If vDisplayCd = HYOJICD_NYUKA Then
			'入荷=入荷+伝なし入庫
			xSql = xSql & "		  AND G_物流ｾﾝﾀｰ在庫F.表示内容CD IN (2,8) "										'Rev 11.6.30 ADD by oisi
		Else
			xSql = xSql & "		  AND G_物流ｾﾝﾀｰ在庫F.表示内容CD = " & vDisplayCd
		End If
		xSql = xSql & " GROUP BY "	
		xSql = xSql & "		 物流ｾﾝﾀｰ仕入先CD "
		xSql = xSql & "		,物流ｾﾝﾀｰCD "
		xSql = xSql & "		,企業CD "
		xSql = xSql & "		,仕入先CD "
		xSql = xSql & "		,小口仕入先CD "
		xSql = xSql & "		,企業食材CD "
		xSql = xSql & "		) WK_次月 "
		xSql = xSql & "			 ON SVG_物流ｾﾝﾀｰ在庫帳票_理論在庫.物流ｾﾝﾀｰ仕入先CD = WK_次月.物流ｾﾝﾀｰ仕入先CD "
		xSql = xSql & "			AND SVG_物流ｾﾝﾀｰ在庫帳票_理論在庫.物流ｾﾝﾀｰCD = WK_次月.物流ｾﾝﾀｰCD "
		xSql = xSql & "			AND SVG_物流ｾﾝﾀｰ在庫帳票_理論在庫.企業CD = WK_次月.企業CD "
		xSql = xSql & "			AND SVG_物流ｾﾝﾀｰ在庫帳票_理論在庫.企業食材CD = WK_次月.企業食材CD "
	End If
	xSql = xSql & "	WHERE "
    xSql = xSql & "		  ( WK_当月.企業CD IS NOT NULL "
		If agintTaishoDay <> "01" Then
			xSql = xSql & "	   OR WK_次月.企業CD IS NOT NULL "
		End If
		xSql = xSql & "		) "
    xSql = xSql & "		AND SVG_物流ｾﾝﾀｰ在庫帳票_理論在庫.SESSIONID = '" & agstrSessionID & "' "
    xSql = xSql & "		AND SVG_物流ｾﾝﾀｰ在庫帳票_理論在庫.作成日時 = '" & agstrSysDate & "'"
	xSql = xSql & " GROUP BY "	
	xSql = xSql & "		 SVG_物流ｾﾝﾀｰ在庫帳票_理論在庫.物流ｾﾝﾀｰ仕入先CD "
	xSql = xSql & "		,SVG_物流ｾﾝﾀｰ在庫帳票_理論在庫.物流ｾﾝﾀｰCD "
	xSql = xSql & "		,SVG_物流ｾﾝﾀｰ在庫帳票_理論在庫.企業CD "
	xSql = xSql & "		,SVG_物流ｾﾝﾀｰ在庫帳票_理論在庫.仕入先CD "
	xSql = xSql & "		,SVG_物流ｾﾝﾀｰ在庫帳票_理論在庫.小口仕入先CD "
	xSql = xSql & "		,SVG_物流ｾﾝﾀｰ在庫帳票_理論在庫.企業食材CD "

	objconn.commandTimeOut=60
	objconn.execute xSql

	if err<>0 then
		call csOutputLogTxt(Err.Number,"afMkWkData(crw.asp):" & Err.Description & "【SQL】" & xSql, "Error", agstrProcId)
		agintError = SQL_NG
		exit function
	end if

	if apEditFlg = "1" then
'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_Bar(1)
'☆☆☆　Satus表示　☆☆☆☆
	end if
	
	'出荷の場合、平均出荷数と消化日を計算する
	if vDisplayCd = HYOJICD_SHUKKA then
		Dim xNDaysAgo
		Dim xPreMonth
		
		'前月を取得
		xPreMonth = left(dateadd("M",-1,agintKijunYear & "/" & agintKijunMonth & "/" & agintKijunDay),7)
		
		'過去1か月の日数
		If Month(DateAdd("d", 1, DateSerial(agintKijunYear, agintKijunMonth, agintKijunDay))) = CLng(agintKijunMonth) Then
		    xDays = Day(DateAdd("d", -1, DateSerial(agintKijunYear, agintKijunMonth, 1))) '基準日前月の月数
		Else
		    xDays = CLng(agintKijunDay)
		End If
		
		xSql = Empty
		xSql = xSql & "	UPDATE "
		xSql = xSql & "		出荷 "
		xSql = xSql & "	SET "
		xSql = xSql & "		平均出荷数 = ROUND(( 0 "
		for xIdx = 0 to xDays - 1
			If CLng(agintKijunDay) - xIdx > 0 Then
				'基準月内
				xSuryo = Right("0" & CStr(CLng(agintKijunDay) - xIdx),2)
				xSql = xSql & " -ISNULL(WK_当月.数量" & xSuryo & ",0) "
			Else
				'基準月前
				xSuryo = Right("0" & CStr(CLng(agintKijunDay) - xIdx) + xDays,2)
				xSql = xSql & " -ISNULL(WK_前月.数量" & xSuryo & ",0) "
			End If
		Next
		xSql = xSql & "		) / " & xDays & " + 0.9999 , 0,1 ) "
		xSql = xSql & "	FROM "
		xSql = xSql & "		SVG_物流ｾﾝﾀｰ在庫帳票_出荷 出荷 "
		xSql = xSql & "		LEFT JOIN "
		xSql = xSql & "		( "
		xSql = xSql & "			SELECT "
		xSql = xSql & "				 物流ｾﾝﾀｰ仕入先CD "
		xSql = xSql & "				,物流ｾﾝﾀｰCD "
		xSql = xSql & "				,企業CD "
		xSql = xSql & "				,仕入先CD "
		xSql = xSql & "				,小口仕入先CD "
		xSql = xSql & "				,企業食材CD "
		For xIdx = 0 To 30
			xSql = xSql & "			,SUM(ISNULL(数量" & Right("00" & xIdx+1,2) & ",0)) 数量" & Right("00" & xIdx+1,2)
		Next
		xSql = xSql & "				"
		xSql = xSql & "			FROM G_物流ｾﾝﾀｰ在庫F "
		xSql = xSql & "			WHERE	表示内容CD = 3 "
		xSql = xSql & "				AND	在庫年月 = '" & agintKijunYear & "/" & agintKijunMonth & "' "
		xSql = xSql & "			GROUP BY "
		xSql = xSql & "				 物流ｾﾝﾀｰ仕入先CD "
		xSql = xSql & "				,物流ｾﾝﾀｰCD "
		xSql = xSql & "				,企業CD "
		xSql = xSql & "				,仕入先CD "
		xSql = xSql & "				,小口仕入先CD "
		xSql = xSql & "				,企業食材CD "
		xSql = xSql & "		) WK_当月"
		xSql = xSql & "				 ON 出荷.物流ｾﾝﾀｰ仕入先CD = WK_当月.物流ｾﾝﾀｰ仕入先CD "
		xSql = xSql & "				AND 出荷.物流ｾﾝﾀｰCD = WK_当月.物流ｾﾝﾀｰCD "
		xSql = xSql & "				AND 出荷.企業CD = WK_当月.企業CD "
		xSql = xSql & "				AND 出荷.企業食材CD = WK_当月.企業食材CD "
		If CLng(agintKijunDay) < xDays Then
			xSql = xSql & "		LEFT JOIN "
			xSql = xSql & "		( "
			xSql = xSql & "			SELECT "
			xSql = xSql & "				 物流ｾﾝﾀｰ仕入先CD "
			xSql = xSql & "				,物流ｾﾝﾀｰCD "
			xSql = xSql & "				,企業CD "
			xSql = xSql & "				,仕入先CD "
			xSql = xSql & "				,小口仕入先CD "
			xSql = xSql & "				,企業食材CD "
			For xIdx = 0 To 30
				xSql = xSql & "			,SUM(ISNULL(数量" & Right("00" & xIdx+1,2) & ",0)) 数量" & Right("00" & xIdx+1,2)
			Next
			xSql = xSql & "				"
			xSql = xSql & "			FROM G_物流ｾﾝﾀｰ在庫F "
			xSql = xSql & "			WHERE	表示内容CD = 3 "
			xSql = xSql & "				AND	在庫年月 = '" & Left(DateAdd("m",-1,agintKijunYear & "/" & agintKijunMonth & "/" & agintKijunDay),7) & "' "
			xSql = xSql & "			GROUP BY "
			xSql = xSql & "				 物流ｾﾝﾀｰ仕入先CD "
			xSql = xSql & "				,物流ｾﾝﾀｰCD "
			xSql = xSql & "				,企業CD "
			xSql = xSql & "				,仕入先CD "
			xSql = xSql & "				,小口仕入先CD "
			xSql = xSql & "				,企業食材CD "
			xSql = xSql & "		) WK_前月"
			xSql = xSql & "				 ON 出荷.物流ｾﾝﾀｰ仕入先CD = WK_前月.物流ｾﾝﾀｰ仕入先CD "
			xSql = xSql & "				AND 出荷.物流ｾﾝﾀｰCD = WK_前月.物流ｾﾝﾀｰCD "
			xSql = xSql & "				AND 出荷.企業CD = WK_前月.企業CD "
			xSql = xSql & "				AND 出荷.企業食材CD = WK_前月.企業食材CD "
		End If
		xSql = xSql & "	WHERE 	出荷.SESSIONID = '" & agstrSessionID & "' "
		xSql = xSql & "		AND 出荷.作成日時 = '" & agstrSysDate & "'"
		xSql = xSql & "		AND ( WK_当月.企業CD IS NOT NULL "
		If CLng(agintKijunDay) < xDays Then
			xSql = xSql & "	   OR WK_前月.企業CD IS NOT NULL "
		End If
		xSql = xSql & "		) "
		
		objconn.commandTimeOut=60
		objconn.execute xSql

		if err<>0 then
			call csOutputLogTxt(Err.Number,"afMkWkData(crw.asp):" & Err.Description & "【SQL】" & xSql, "Error", agstrProcId)
			agintError = SQL_NG
			exit function
		end if
		
	if apEditFlg = "1" then
'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_Bar(1)
'☆☆☆　Satus表示　☆☆☆☆
	end if
		'基準日を基点とする
		If CLng(agintKijunDay) >= CLng(agintTaishoDay) Then
			xSuryo = agintKijunDay - agintTaishoDay + 1
		Else
			xSuryo = agintKijunDay - agintTaishoDay + agintTaishoLast + 1
		End If
		
		'消化日更新
		xSql = Empty
		xSql = xSql & "	UPDATE "
		xSql = xSql & "		出荷 "
		xSql = xSql & "	SET "
		xSql = xSql & "		出荷.消化日 = ( "
		xSql = xSql & "			CASE	WHEN 出荷.平均出荷数 IS NULL THEN NULL "
		xSql = xSql & "			WHEN 出荷.平均出荷数 = 0 THEN NULL "
		xSql = xSql & "			ELSE SUBSTRING(CONVERT(VARCHAR,DATEADD(DAY,FLOOR(ISNULL(理論在庫.理論在庫数量" & Right("0" & xSuryo,2) & ",0)/出荷.平均出荷数),'" & agintKijunYear & "/" & agintKijunMonth & "/" & agintKijunDay & "'),111),6,5) "
		xSql = xSql & "			END "
		xSql = xSql & "		) "
		xSql = xSql & "	FROM "
		xSql = xSql & "		SVG_物流ｾﾝﾀｰ在庫帳票_出荷 出荷 "
		xSql = xSql & "		LEFT JOIN "
		xSql = xSql & "		SVG_物流ｾﾝﾀｰ在庫帳票_理論在庫 理論在庫 "
		xSql = xSql & "			ON  出荷.SESSIONID = 理論在庫.SESSIONID "
		xSql = xSql & "			AND 出荷.作成日時 = 理論在庫.作成日時 "
		xSql = xSql & "			AND 出荷.物流ｾﾝﾀｰ仕入先CD = 理論在庫.物流ｾﾝﾀｰ仕入先CD "
		xSql = xSql & "			AND 出荷.物流ｾﾝﾀｰCD = 理論在庫.物流ｾﾝﾀｰCD "
		xSql = xSql & "			AND 出荷.企業CD = 理論在庫.企業CD "
		xSql = xSql & "			AND 出荷.仕入先CD = 理論在庫.仕入先CD "
		xSql = xSql & "			AND 出荷.小口仕入先CD = 理論在庫.小口仕入先CD "
		xSql = xSql & "			AND 出荷.企業食材CD = 理論在庫.企業食材CD "
		xSql = xSql & "	WHERE "
		xSql = xSql & "			出荷.SESSIONID = '" & agstrSessionID & "' "
		xSql = xSql & "		AND 出荷.作成日時 = '" & agstrSysDate & "' "
		'SQL実行
		objconn.commandTimeOut=60
		objconn.execute xSql
		if err<>0 then
			call csOutputLogTxt(Err.Number,"afMkWkData(crw.asp):" & Err.Description & "【SQL】" & xSql, "Error", agstrProcId)
			agintError = SQL_NG
			exit function
		end if
		
		'当日を基点とする
		If CLng(Mid(agstrSysDate,9,2)) >= CLng(agintTaishoDay) Then
			xSuryo = CLng(Mid(agstrSysDate,9,2)) - agintTaishoDay + 1
		Else
			xSuryo = CLng(Mid(agstrSysDate,9,2)) - agintTaishoDay + agintTaishoLast + 1
		End If
		
		'出荷予測反映
		If CDate(agstrSysDate) >= CDate(agintTaishoDate) And CDate(agstrSysDate) < CDate(DateAdd("m",1,agintTaishoDate)) Then
			xSql = Empty
			xSql = xSql & "	UPDATE "
			xSql = xSql & "		出荷 "
			xSql = xSql & "	SET 出荷.出力ﾌﾗｸﾞ = 出荷.出力ﾌﾗｸﾞ"
			For xIdx = xSuryo To agintTaishoCount
				If CLng(xIdx + agintShukkaYosoku) <= CLng(agintTaishoLast) Then
					xSql = xSql & "	,出荷.出荷数量" & Right("0" + CStr(xIdx + agintShukkaYosoku),2) & " = CASE WHEN 出荷.平均出荷数 = 0 THEN NULL ELSE 出荷.平均出荷数 END"
				End If
			Next
			xSql = xSql & "	FROM "
			xSql = xSql & "		SVG_物流ｾﾝﾀｰ在庫帳票_出荷 出荷 "
			xSql = xSql & "	WHERE "
			xSql = xSql & "			出荷.SESSIONID = '" & agstrSessionID & "' "
			xSql = xSql & "		AND 出荷.作成日時 = '" & agstrSysDate & "' "
			'xSql = xSql & "		AND 出荷.平均出荷数 <> 0 "
			
			objconn.commandTimeOut=60
			objconn.execute xSql
		
			if err<>0 then
				call csOutputLogTxt(Err.Number,"afMkWkData(crw.asp):" & Err.Description & "【SQL】" & xSql, "Error", agstrProcId)
				agintError = SQL_NG
				exit function
			end if
		
		End If
		
		'出力ﾌﾗｸﾞ更新
		Select Case CStr(agintShiboriFlg)
		Case "2","3"
			xSql = ""
			xSql = xSql & "UPDATE 理論在庫"
			xSql = xSql & "   SET 理論在庫.出力ﾌﾗｸﾞ = 0"
			xSql = xSql & "  FROM SVG_物流ｾﾝﾀｰ在庫帳票_理論在庫 理論在庫"
			xSql = xSql & "  LEFT JOIN"
			xSql = xSql & "		  (SELECT 物流ｾﾝﾀｰ仕入先CD "
			xSql = xSql & "             , 物流ｾﾝﾀｰCD "
			xSql = xSql & "             , 企業CD "
			xSql = xSql & "             , 仕入先CD "
			xSql = xSql & "             , 小口仕入先CD "
			xSql = xSql & "             , 企業食材CD "
			For xIdx = 0 To 30
				xSql = xSql & "             , SUM(ISNULL(数量" & Right("00" & xIdx+1,2) & ",0)) 数量" & Right("00" & xIdx+1,2)
			Next
			xSql = xSql & "          FROM G_物流ｾﾝﾀｰ在庫F "
			xSql = xSql & "         WHERE 表示内容CD = 3 "
			xSql = xSql & "           AND 在庫年月 = '" & agintKijunYear & "/" & agintKijunMonth & "'"
			xSql = xSql & "         GROUP BY "
			xSql = xSql & "               物流ｾﾝﾀｰ仕入先CD "
			xSql = xSql & "             , 物流ｾﾝﾀｰCD "
			xSql = xSql & "             , 企業CD "
			xSql = xSql & "             , 仕入先CD "
			xSql = xSql & "             , 小口仕入先CD "
			xSql = xSql & "             , 企業食材CD "
			xSql = xSql & "       ) WK_当月"
			xSql = xSql & "    ON 理論在庫.物流ｾﾝﾀｰ仕入先CD = WK_当月.物流ｾﾝﾀｰ仕入先CD "
			xSql = xSql & "   AND 理論在庫.物流ｾﾝﾀｰCD       = WK_当月.物流ｾﾝﾀｰCD "
			xSql = xSql & "   AND 理論在庫.企業CD           = WK_当月.企業CD "
			xSql = xSql & "   AND 理論在庫.企業食材CD       = WK_当月.企業食材CD "
			If CLng(agintKijunDay) <= agintShiboriNissu Then
				xSql = xSql & "  LEFT JOIN"
				xSql = xSql & "		  (SELECT 物流ｾﾝﾀｰ仕入先CD "
				xSql = xSql & "             , 物流ｾﾝﾀｰCD "
				xSql = xSql & "             , 企業CD "
				xSql = xSql & "             , 仕入先CD "
				xSql = xSql & "             , 小口仕入先CD "
				xSql = xSql & "             , 企業食材CD "
				For xIdx = 0 To 30
					xSql = xSql & "             ,SUM(ISNULL(数量" & Right("00" & xIdx+1,2) & ",0)) 数量" & Right("00" & xIdx+1,2)
				Next
				xSql = xSql & "          FROM G_物流ｾﾝﾀｰ在庫F "
				xSql = xSql & "         WHERE 表示内容CD = 3 "
				xSql = xSql & "           AND 在庫年月 = '" & Left(DateAdd("m",-1,agintKijunYear & "/" & agintKijunMonth & "/" & agintKijunDay),7) & "' "
				xSql = xSql & "         GROUP BY "
				xSql = xSql & "               物流ｾﾝﾀｰ仕入先CD "
				xSql = xSql & "             , 物流ｾﾝﾀｰCD "
				xSql = xSql & "             , 企業CD "
				xSql = xSql & "             , 仕入先CD "
				xSql = xSql & "             , 小口仕入先CD "
				xSql = xSql & "             , 企業食材CD "
				xSql = xSql & "       ) WK_前月"
				xSql = xSql & "    ON 理論在庫.物流ｾﾝﾀｰ仕入先CD = WK_前月.物流ｾﾝﾀｰ仕入先CD "
				xSql = xSql & "   AND 理論在庫.物流ｾﾝﾀｰCD       = WK_前月.物流ｾﾝﾀｰCD "
				xSql = xSql & "   AND 理論在庫.企業CD           = WK_前月.企業CD "
				xSql = xSql & "   AND 理論在庫.企業食材CD       = WK_前月.企業食材CD "
			End If
			xSql = xSql & "  LEFT JOIN"
			xSql = xSql & "       SVG_物流ｾﾝﾀｰ在庫帳票_出荷 出荷"
			xSql = xSql & "    ON 理論在庫.SESSIONID        = 出荷.SESSIONID"
			xSql = xSql & "   AND 理論在庫.作成日時         = 出荷.作成日時"
			xSql = xSql & "   AND 理論在庫.物流ｾﾝﾀｰ仕入先CD = 出荷.物流ｾﾝﾀｰ仕入先CD"
			xSql = xSql & "   AND 理論在庫.物流ｾﾝﾀｰCD       = 出荷.物流ｾﾝﾀｰCD"
			xSql = xSql & "   AND 理論在庫.企業CD           = 出荷.企業CD"
			xSql = xSql & "   AND 理論在庫.仕入先CD         = 出荷.仕入先CD"
			xSql = xSql & "   AND 理論在庫.小口仕入先CD     = 出荷.小口仕入先CD"
			xSql = xSql & "   AND 理論在庫.企業食材CD       = 出荷.企業食材CD"
			xSql = xSql & " WHERE 理論在庫.SESSIONID = '" & agstrSessionID & "' "
			xSql = xSql & "   AND 理論在庫.作成日時 = '" & agstrSysDate & "' "
			xSql = xSql & "	  AND (0 "
			For xIdx = 0 To agintShiboriNissu
				If CLng(agintKijunDay) - xIdx > 0 Then
					xSuryo = Right("0" & CStr(CLng(agintKijunDay) - xIdx),2)
					xSql = xSql & "	- ISNULL(WK_当月.数量" & xSuryo & ",0) "
				Else
					xSuryo = Right("0" & CStr(CLng(agintKijunDay) - xIdx) + CLng(agintTaishoLast),2)
					xSql = xSql & "	- ISNULL(WK_前月.数量" & xSuryo & ",0) "
				End If
			Next
			If agintShiboriFlg = "2" Then
				xSql = xSql & "	) > ( ISNULL(出荷.平均出荷数,0) * " & (agintShiboriNissu) * agintShiboriShukkasu & " / 100 ) "
			Else
				xSql = xSql & "	) > " & (agintShiboriNissu) * agintShiboriShukkasu
			End If
		Case "4"
			xSql = ""
			xSql = xSql & "UPDATE 理論在庫"
			xSql = xSql & "   SET 理論在庫.出力ﾌﾗｸﾞ = 0"
			xSql = xSql & "  FROM SVG_物流ｾﾝﾀｰ在庫帳票_理論在庫 理論在庫"
			xSql = xSql & "  LEFT JOIN"
			xSql = xSql & "       SVG_物流ｾﾝﾀｰ在庫帳票_出荷 出荷"
			xSql = xSql & "    ON 理論在庫.SESSIONID        = 出荷.SESSIONID"
			xSql = xSql & "   AND 理論在庫.作成日時         = 出荷.作成日時"
			xSql = xSql & "   AND 理論在庫.物流ｾﾝﾀｰ仕入先CD = 出荷.物流ｾﾝﾀｰ仕入先CD"
			xSql = xSql & "   AND 理論在庫.物流ｾﾝﾀｰCD       = 出荷.物流ｾﾝﾀｰCD"
			xSql = xSql & "   AND 理論在庫.企業CD           = 出荷.企業CD"
			xSql = xSql & "   AND 理論在庫.仕入先CD         = 出荷.仕入先CD"
			xSql = xSql & "   AND 理論在庫.小口仕入先CD     = 出荷.小口仕入先CD"
			xSql = xSql & "   AND 理論在庫.企業食材CD       = 出荷.企業食材CD"
			xSql = xSql & " WHERE 理論在庫.SESSIONID = '" & agstrSessionID & "' "
			xSql = xSql & "   AND 理論在庫.作成日時 = '" & agstrSysDate & "' "
			xSql = xSql & "   AND CASE WHEN IsNull(出荷.消化日, '') = ''"
			xSql = xSql & "            THEN '9999/99/99'"
			xSql = xSql & "            ELSE 出荷.消化日"
			If agintShiboriShokaFlg = "0" Then
				xSql = xSql & "        END > '" & agintShokaMonth & "/" & agintShokaDay & "' "
			Else
				xSql = xSql & "        END < '" & agintShokaMonth & "/" & agintShokaDay & "' "
			End If
		End Select
		
		'SQL実行
		objconn.commandTimeOut=60
		objconn.execute xSql
		if err<>0 then
			call csOutputLogTxt(Err.Number,"afMkWkData(crw.asp):" & Err.Description & "【SQL】" & xSql, "Error", agstrProcId)
			agintError = SQL_NG
			exit function
		end if
		
	end if

	if apEditFlg = "1" then
'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_Bar(1)
'☆☆☆　Satus表示　☆☆☆☆
	end if
	
	afMkWkData = true		'戻り値ｾｯﾄ

end function


function afUpdateRironZaiko()
'************************************************************************
'*  関数名      : function afUpdateRironZaiko
'*  機能概要    : 理論在庫洗い替え
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : Rev 16.7.13にafMkWkDataから分離
'*  更新履歴    : Rev 15.12.4  理論在庫洗い替え処理の修正 by 高木
'*              :               - 未来日の伝なし出荷数が考慮できていない不具合対応（理論在庫洗い替え処理のタイミングを変更）
'*              :               - 入荷予定数を理論在庫数に加味する改修の不備対応
'*              : Rev 16.7.13  No.16_029 検品後の入庫予定数反映制御（#587） 理論在庫の算出方法修正 by 吉村
'************************************************************************
Dim xSql
Dim xIdx
Dim xSuryo
    
    afUpdateRironZaiko = False
    
	'-- 当日を基点とする
	If CLng(Mid(agstrSysDate,9,2)) >= CLng(agintTaishoDay) Then
		xSuryo = CLng(Mid(agstrSysDate,9,2)) - agintTaishoDay + 1
	Else
		xSuryo = CLng(Mid(agstrSysDate,9,2)) - agintTaishoDay + agintTaishoLast + 1
	End If

	For xIdx = xSuryo To agintTaishoCount
		If CLng(xIdx + agintShukkaYosoku) <= CLng(agintTaishoLast) Then
			xSql = ""
			xSql = xSql & "	UPDATE "
			xSql = xSql & "		理論在庫 "
			xSql = xSql & "	SET 理論在庫.理論在庫数量" & Right("0" + CStr(xIdx + agintShukkaYosoku),2)
			If CStr(xIdx + agintShukkaYosoku - 1) = "0" Then
				xSql = xSql & "	= ISNULL(前月理論残,0) "
			Else
				'-- 前日実在庫数がなければ前日理論残数、あれば前日実在庫数
				xSql = xSql & "	= ISNULL(実在庫.実在庫数量" & Right("0" + CStr(xIdx + agintShukkaYosoku - 1),2) & ", ISNULL(理論在庫.理論在庫数量" & Right("0" + CStr(xIdx + agintShukkaYosoku - 1),2) & ",0)) "
			End If
			xSql = xSql & "	+ ISNULL(入荷.入荷数量" & Right("0" + CStr(xIdx + agintShukkaYosoku),2) & ",0) "
			xSql = xSql & "	+ ISNULL(未検品入荷予定.未検品入荷予定数量" & Right("0" + CStr(xIdx + agintShukkaYosoku),2) & ",0) "
			xSql = xSql & "	- ISNULL(出荷.出荷数量" & Right("0" + CStr(xIdx + agintShukkaYosoku),2) & ",0) "
			xSql = xSql & "	- ISNULL(伝なし他.伝なし他数量" & Right("0" + CStr(xIdx + agintShukkaYosoku),2) & ",0) "
			xSql = xSql & "	FROM "
			xSql = xSql & "		SVG_物流ｾﾝﾀｰ在庫帳票_理論在庫 理論在庫 "
			xSql = xSql & " LEFT JOIN"
			xSql = xSql & " SVG_物流ｾﾝﾀｰ在庫帳票_未検品入荷予定 未検品入荷予定"		'1
			xSql = xSql & " ON  理論在庫.SESSIONID=未検品入荷予定.SESSIONID"
			xSql = xSql & " AND 理論在庫.作成日時=未検品入荷予定.作成日時"
			xSql = xSql & " AND 理論在庫.物流ｾﾝﾀｰ仕入先CD=未検品入荷予定.物流ｾﾝﾀｰ仕入先CD"
			xSql = xSql & " AND 理論在庫.物流ｾﾝﾀｰCD=未検品入荷予定.物流ｾﾝﾀｰCD"
			xSql = xSql & " AND 理論在庫.企業CD=未検品入荷予定.企業CD"
			xSql = xSql & " AND 理論在庫.仕入先CD=未検品入荷予定.仕入先CD"
			xSql = xSql & " AND 理論在庫.小口仕入先CD=未検品入荷予定.小口仕入先CD"
			xSql = xSql & " AND 理論在庫.企業食材CD=未検品入荷予定.企業食材CD"
			xSql = xSql & " LEFT JOIN"
			xSql = xSql & " SVG_物流ｾﾝﾀｰ在庫帳票_入荷 入荷"		'2,8
			xSql = xSql & " ON  理論在庫.SESSIONID=入荷.SESSIONID"
			xSql = xSql & " AND 理論在庫.作成日時=入荷.作成日時"
			xSql = xSql & " AND 理論在庫.物流ｾﾝﾀｰ仕入先CD=入荷.物流ｾﾝﾀｰ仕入先CD"
			xSql = xSql & " AND 理論在庫.物流ｾﾝﾀｰCD=入荷.物流ｾﾝﾀｰCD"
			xSql = xSql & " AND 理論在庫.企業CD=入荷.企業CD"
			xSql = xSql & " AND 理論在庫.仕入先CD=入荷.仕入先CD"
			xSql = xSql & " AND 理論在庫.小口仕入先CD=入荷.小口仕入先CD"
			xSql = xSql & " AND 理論在庫.企業食材CD=入荷.企業食材CD"
			xSql = xSql & " LEFT JOIN"
			xSql = xSql & " SVG_物流ｾﾝﾀｰ在庫帳票_出荷 出荷"		'3
			xSql = xSql & " ON  理論在庫.SESSIONID=出荷.SESSIONID"
			xSql = xSql & " AND 理論在庫.作成日時=出荷.作成日時"
			xSql = xSql & " AND 理論在庫.物流ｾﾝﾀｰ仕入先CD=出荷.物流ｾﾝﾀｰ仕入先CD"
			xSql = xSql & " AND 理論在庫.物流ｾﾝﾀｰCD=出荷.物流ｾﾝﾀｰCD"
			xSql = xSql & " AND 理論在庫.企業CD=出荷.企業CD"
			xSql = xSql & " AND 理論在庫.仕入先CD=出荷.仕入先CD"
			xSql = xSql & " AND 理論在庫.小口仕入先CD=出荷.小口仕入先CD"
			xSql = xSql & " AND 理論在庫.企業食材CD=出荷.企業食材CD"
			xSql = xSql & " LEFT JOIN"
			xSql = xSql & " SVG_物流ｾﾝﾀｰ在庫帳票_伝なし他 伝なし他"	'4
			xSql = xSql & " ON  理論在庫.SESSIONID=伝なし他.SESSIONID"
			xSql = xSql & " AND 理論在庫.作成日時=伝なし他.作成日時"
			xSql = xSql & " AND 理論在庫.物流ｾﾝﾀｰ仕入先CD=伝なし他.物流ｾﾝﾀｰ仕入先CD"
			xSql = xSql & " AND 理論在庫.物流ｾﾝﾀｰCD=伝なし他.物流ｾﾝﾀｰCD"
			xSql = xSql & " AND 理論在庫.企業CD=伝なし他.企業CD"
			xSql = xSql & " AND 理論在庫.仕入先CD=伝なし他.仕入先CD"
			xSql = xSql & " AND 理論在庫.小口仕入先CD=伝なし他.小口仕入先CD"
			xSql = xSql & " AND 理論在庫.企業食材CD=伝なし他.企業食材CD"
			xSql = xSql & " LEFT JOIN"
			xSql = xSql & " SVG_物流ｾﾝﾀｰ在庫帳票_実在庫 実在庫"		'5
			xSql = xSql & " ON  理論在庫.SESSIONID=実在庫.SESSIONID"
			xSql = xSql & " AND 理論在庫.作成日時=実在庫.作成日時"
			xSql = xSql & " AND 理論在庫.物流ｾﾝﾀｰ仕入先CD=実在庫.物流ｾﾝﾀｰ仕入先CD"
			xSql = xSql & " AND 理論在庫.物流ｾﾝﾀｰCD=実在庫.物流ｾﾝﾀｰCD"
			xSql = xSql & " AND 理論在庫.企業CD=実在庫.企業CD"
			xSql = xSql & " AND 理論在庫.仕入先CD=実在庫.仕入先CD"
			xSql = xSql & " AND 理論在庫.小口仕入先CD=実在庫.小口仕入先CD"
			xSql = xSql & " AND 理論在庫.企業食材CD=実在庫.企業食材CD"
			xSql = xSql & "	WHERE "
			xSql = xSql & "			出荷.SESSIONID = '" & agstrSessionID & "' "
			xSql = xSql & "		AND 出荷.作成日時 = '" & agstrSysDate & "' "
			
			objconn.commandTimeOut=60
			objconn.execute xSql
			
			If err <> 0 Then
				call csOutputLogTxt(Err.Number,"afUpdateRironZaiko(crw.asp):" & Err.Description & "【SQL】" & xSql, "Error", agstrProcId)
				agintError = SQL_NG
				Exit Function
			End If
		End If
	Next
    
    afUpdateRironZaiko = True
    
end function


function afOpenRpt()
'************************************************************************
'*  関数名　　: function afOpenRpt() 
'*  版数　　　: 001
'*  機能概要　: ﾚﾎﾟｰﾄ表示
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2011/04/07 Rev 11.4.7 新規作成  by oisi
'************************************************************************
Dim xSql			'SQL文
Dim xTemp
Dim xArray()
Dim xobjSvf		'帳票エンジン
Dim xDelete
Dim xSelect
Dim xFrom
	
	on error resume next
	
	afOpenRpt = false
	
	'SQL本文作成
	xFrom = Empty
	xFrom = xFrom & " FROM"
	xFrom = xFrom & " SVG_物流ｾﾝﾀｰ在庫帳票_理論在庫 A"
	xFrom = xFrom & " LEFT JOIN"
	xFrom = xFrom & " SVG_物流ｾﾝﾀｰ在庫帳票_入荷予定 B"
	xFrom = xFrom & " ON  A.SESSIONID=B.SESSIONID"
	xFrom = xFrom & " AND A.作成日時=B.作成日時"
	xFrom = xFrom & " AND A.物流ｾﾝﾀｰ仕入先CD=B.物流ｾﾝﾀｰ仕入先CD"
	xFrom = xFrom & " AND A.物流ｾﾝﾀｰCD=B.物流ｾﾝﾀｰCD"
	xFrom = xFrom & " AND A.企業CD=B.企業CD"
	xFrom = xFrom & " AND A.仕入先CD=B.仕入先CD"
	xFrom = xFrom & " AND A.小口仕入先CD=B.小口仕入先CD"
	xFrom = xFrom & " AND A.企業食材CD=B.企業食材CD"
	xFrom = xFrom & " LEFT JOIN"
	xFrom = xFrom & " SVG_物流ｾﾝﾀｰ在庫帳票_入荷 C"
	xFrom = xFrom & " ON  A.SESSIONID=C.SESSIONID"
	xFrom = xFrom & " AND A.作成日時=C.作成日時"
	xFrom = xFrom & " AND A.物流ｾﾝﾀｰ仕入先CD=C.物流ｾﾝﾀｰ仕入先CD"
	xFrom = xFrom & " AND A.物流ｾﾝﾀｰCD=C.物流ｾﾝﾀｰCD"
	xFrom = xFrom & " AND A.企業CD=C.企業CD"
	xFrom = xFrom & " AND A.仕入先CD=C.仕入先CD"
	xFrom = xFrom & " AND A.小口仕入先CD=C.小口仕入先CD"
	xFrom = xFrom & " AND A.企業食材CD=C.企業食材CD"
	xFrom = xFrom & " LEFT JOIN"
	xFrom = xFrom & " SVG_物流ｾﾝﾀｰ在庫帳票_出荷 D"
	xFrom = xFrom & " ON  A.SESSIONID=D.SESSIONID"
	xFrom = xFrom & " AND A.作成日時=D.作成日時"
	xFrom = xFrom & " AND A.物流ｾﾝﾀｰ仕入先CD=D.物流ｾﾝﾀｰ仕入先CD"
	xFrom = xFrom & " AND A.物流ｾﾝﾀｰCD=D.物流ｾﾝﾀｰCD"
	xFrom = xFrom & " AND A.企業CD=D.企業CD"
	xFrom = xFrom & " AND A.仕入先CD=D.仕入先CD"
	xFrom = xFrom & " AND A.小口仕入先CD=D.小口仕入先CD"
	xFrom = xFrom & " AND A.企業食材CD=D.企業食材CD"
	xFrom = xFrom & " LEFT JOIN"
	xFrom = xFrom & " SVG_物流ｾﾝﾀｰ在庫帳票_伝なし他 E"
	xFrom = xFrom & " ON  A.SESSIONID=E.SESSIONID"
	xFrom = xFrom & " AND A.作成日時=E.作成日時"
	xFrom = xFrom & " AND A.物流ｾﾝﾀｰ仕入先CD=E.物流ｾﾝﾀｰ仕入先CD"
	xFrom = xFrom & " AND A.物流ｾﾝﾀｰCD=E.物流ｾﾝﾀｰCD"
	xFrom = xFrom & " AND A.企業CD=E.企業CD"
	xFrom = xFrom & " AND A.仕入先CD=E.仕入先CD"
	xFrom = xFrom & " AND A.小口仕入先CD=E.小口仕入先CD"
	xFrom = xFrom & " AND A.企業食材CD=E.企業食材CD"
	xFrom = xFrom & " LEFT JOIN"
	xFrom = xFrom & " SVG_物流ｾﾝﾀｰ在庫帳票_実在庫 F"
	xFrom = xFrom & " ON  A.SESSIONID=F.SESSIONID"
	xFrom = xFrom & " AND A.作成日時=F.作成日時"
	xFrom = xFrom & " AND A.物流ｾﾝﾀｰ仕入先CD=F.物流ｾﾝﾀｰ仕入先CD"
	xFrom = xFrom & " AND A.物流ｾﾝﾀｰCD=F.物流ｾﾝﾀｰCD"
	xFrom = xFrom & " AND A.企業CD=F.企業CD"
	xFrom = xFrom & " AND A.仕入先CD=F.仕入先CD"
	xFrom = xFrom & " AND A.小口仕入先CD=F.小口仕入先CD"
	xFrom = xFrom & " AND A.企業食材CD=F.企業食材CD"
	xFrom = xFrom & " LEFT JOIN"
	xFrom = xFrom & " SVG_物流ｾﾝﾀｰ在庫帳票_差異 G"
	xFrom = xFrom & " ON  A.SESSIONID=G.SESSIONID"
	xFrom = xFrom & " AND A.作成日時=G.作成日時"
	xFrom = xFrom & " AND A.物流ｾﾝﾀｰ仕入先CD=G.物流ｾﾝﾀｰ仕入先CD"
	xFrom = xFrom & " AND A.物流ｾﾝﾀｰCD=G.物流ｾﾝﾀｰCD"
	xFrom = xFrom & " AND A.企業CD=G.企業CD"
	xFrom = xFrom & " AND A.仕入先CD=G.仕入先CD"
	xFrom = xFrom & " AND A.小口仕入先CD=G.小口仕入先CD"
	xFrom = xFrom & " AND A.企業食材CD=G.企業食材CD"
	xFrom = xFrom & " WHERE"
	xFrom = xFrom & " A.SESSIONID='" & agstrSessionID & "'"
	xFrom = xFrom & " AND A.作成日時='" & agstrSysDate & "'"
	
	'DELETE文作成
	xDelete = Empty
	xDelete = xDelete & " DELETE FROM"
	xDelete = xDelete & " SVG_物流ｾﾝﾀｰ在庫帳票_理論在庫"
	xDelete = xDelete & " WHERE"
	xDelete = xDelete & "		SESSIONID='" & agstrSessionID & "'"
	xDelete = xDelete & " AND 作成日時='" & agstrSysDate & "'"
	'企業食材と物流ｾﾝﾀｰで検索
	'xDelete = xDelete & " AND 企業食材CD IN ("
	'xDelete = xDelete & " SELECT A.企業食材CD"
	xDelete = xDelete & " AND CONVERT(VARCHAR,物流ｾﾝﾀｰCD) + CONVERT(VARCHAR,企業食材CD) IN ("
	xDelete = xDelete & " SELECT CONVERT(VARCHAR,A.物流ｾﾝﾀｰCD) + CONVERT(VARCHAR,A.企業食材CD)"
	'SQL結合
	xDelete = xDelete & xFrom
	xDelete = xDelete & " AND A.前月理論残 = 0"
	xDelete = xDelete & " AND B.SESSIONID IS NULL"
	xDelete = xDelete & " AND C.SESSIONID IS NULL"
	xDelete = xDelete & " AND D.SESSIONID IS NULL"
	xDelete = xDelete & " AND E.SESSIONID IS NULL"
	xDelete = xDelete & " AND F.SESSIONID IS NULL"
	xDelete = xDelete & " )"
	
	'未在庫データを削除
	objconn.commandTimeOut=60
	objconn.execute xDelete

	if err<>0 then
		call csOutputLogTxt(Err.Number,"afMkWkData(crw.asp):" & Err.Description & "【SQL】" & xDelete, "Error", agstrProcId)
		agintError = SQL_NG
		exit function
	end if
	
	'合計データ改行用の明細データを出力
	If agintGassanFlg = "1" And agintPageButsu = "0" Then
		xSql = ""
		xSql = xSql & "INSERT INTO SVG_物流ｾﾝﾀｰ在庫帳票_理論在庫"
		xSql = xSql & "     ( SESSIONID"
		xSql = xSql & "     , 作成日時"
		xSql = xSql & "     , 物流ｾﾝﾀｰ仕入先CD"
		xSql = xSql & "     , 物流ｾﾝﾀｰCD"
		xSql = xSql & "     , 物流ｾﾝﾀｰ名称"
		xSql = xSql & "     , 企業CD"
		xSql = xSql & "     , 仕入先CD"
		xSql = xSql & "     , 仕入先名称"
		xSql = xSql & "     , 小口仕入先CD"
		xSql = xSql & "     , 小口仕入先名称"
		xSql = xSql & "     , 企業食材CD"
		xSql = xSql & "     , 食材名"
		xSql = xSql & "     , 基準日"
		xSql = xSql & "     , 出力ﾌﾗｸﾞ"
		xSql = xSql & "     ) "
		xSql = xSql & "SELECT DISTINCT SESSIONID"
		xSql = xSql & "     , 作成日時"
		xSql = xSql & "     , 物流ｾﾝﾀｰ仕入先CD"
		xSql = xSql & "     , 99999 AS 物流ｾﾝﾀｰCD"
		xSql = xSql & "     , '' AS 物流ｾﾝﾀｰ名称"
		xSql = xSql & "     , 企業CD"
		xSql = xSql & "     , 仕入先CD"
		xSql = xSql & "     , 仕入先名称"
		xSql = xSql & "     , 小口仕入先CD"
		xSql = xSql & "     , 小口仕入先名称"
		xSql = xSql & "     , 企業食材CD"
		xSql = xSql & "     , 食材名"
		xSql = xSql & "     , 基準日"
		xSql = xSql & "     , 1"
		xSql = xSql & "  FROM SVG_物流ｾﾝﾀｰ在庫帳票_理論在庫 A"
		xSql = xSql & " WHERE SESSIONID='" & agstrSessionID & "'"
		xSql = xSql & "   AND 作成日時='" & agstrSysDate & "'"
		If CStr(agintShiboriFlg) = "2" Or CStr(agintShiboriFlg) = "3" Or CStr(agintShiboriFlg) = "4" Then
			xSql = xSql & "   AND 出力ﾌﾗｸﾞ=1"
		End If
		'SQL実行
		objconn.commandTimeOut=60
		objconn.execute xSql
		if err<>0 then
			call csOutputLogTxt(Err.Number,"afMkWkData(crw.asp):" & Err.Description & "【SQL】" & xDelete, "Error", agstrProcId)
			agintError = SQL_NG
			exit function
		end if
	End If
	
	'SELECT文作成
	xSelect = Empty
	xSelect = xSelect & " SELECT"
	xSelect = xSelect & " *,A.*"
	xSelect = xSelect & ",(CASE WHEN A.仕入先CD=0 AND A.小口仕入先CD=0 THEN 1 ELSE 0 END) AS 仕入先ﾌﾗｸﾞ"
	xSelect = xSelect & ",(CONVERT(VARCHAR,A.仕入先CD)+CONVERT(VARCHAR,A.小口仕入先CD)"
	if agintGassanFlg = Empty or agintGassanFlg = "0" then
		xSelect = xSelect & "+CONVERT(VARCHAR,A.物流ｾﾝﾀｰCD)"
	End If
	If agintPageShoku = "0" Then
		xSelect = xSelect & "+CONVERT(VARCHAR,A.企業食材CD)"
	End If
	If agintPageButsu = "0" Then
		xSelect = xSelect & "+CONVERT(VARCHAR,A.物流ｾﾝﾀｰCD)"
	End If
	xSelect = xSelect & ") AS 改ページキー"
	xSelect = xSelect & "," & agintTaishoDay & " 始日"
	xSelect = xSelect & "," & agintTaishoLast & " 末日"
	xSelect = xSelect & "," & agintTaishoCount & " 日数"
	xSelect = xSelect & "," & agintShukkaYosoku & " 予測"
	xSelect = xSelect & "," & Replace(agintTaishoDate,"/","") & " 対象期間FROM"
	xSelect = xSelect & "," & Replace(agintTaishoTo,"/","") & " 対象期間TO"
	'SQL結合
	xSelect = xSelect & xFrom
	If CStr(agintShiboriFlg) = "2" Or CStr(agintShiboriFlg) = "3" Or CStr(agintShiboriFlg) = "4" Then
		xSelect = xSelect & " AND A.出力ﾌﾗｸﾞ=1"
	End If
	xSelect = xSelect & " ORDER BY"
	if agintGassanFlg = Empty or agintGassanFlg = "0" then
		xSelect = xSelect & " A.物流ｾﾝﾀｰCD"
		xSelect = xSelect & ",仕入先ﾌﾗｸﾞ"
		xSelect = xSelect & ",A.小口仕入先CD"
		xSelect = xSelect & ",A.仕入先CD"
		xSelect = xSelect & ",A.企業食材CD"
	elseif agintGassanFlg = "1" then
		xSelect = xSelect & " 仕入先ﾌﾗｸﾞ"
		xSelect = xSelect & ",A.小口仕入先CD"
		xSelect = xSelect & ",A.仕入先CD"
		xSelect = xSelect & ",A.企業食材CD"
		xSelect = xSelect & ",A.物流ｾﾝﾀｰCD"
	end if
	
	'帳票データの存在チェック
	Select Case csIsReportDataExist(xSelect, True)
		Case SQL_NG
			'SQLエラー
			agintError = SQL_NG
			Call csOutputLogTxt(err.number, "afOpenRpt(crw.asp):" & err.Description & "【SQL】" & xSelect, "Error",agstrProcId)
			Exit Function
		Case SQL_DATA_NONE
			'データ無し
			agintError = SQL_DATA_NONE
			Exit Function
	End Select
	
	'帳票エンジンのオブジェクト生成
	Set xobjSvf = New SvfAccessor
	
	'レイアウトファイル名
	If agintGassanFlg = "1" Then
		xobjSvf.pLayoutFileName = "ggr380_2.xml"
	Else
		xobjSvf.pLayoutFileName = "ggr380_1.xml"
	End If
	
	'データ抽出SQL
	xobjSvf.pSql = xSelect
	'出力形式(ページ,日付,時間)
	xobjSvf.SetFormat Request("hidPage"), Request("hidDate"), Request("hidTime")
	
	'帳票出力処理実行
	fName = xobjSvf.Execute()
	bRunSuccess = (fName <> "")
	
	'オブジェクトの破棄
	Set xobjSvf = Nothing

	call csSetPGSTATUS_F()
	call csClsPGSTATUS()

	'操作監視履歴(検索終了)
	If (bRunSuccess And PG_KANSHI="ON") Then
		If PG_KANSHI="ON" Then
			Call cfSrchWriteEndLog(true,agstrSysDate)
		End If
		
		Call SendActiveXHTML_PDF(true,"opener.parent.fraKensaku.afPreview();")
	Else
		Call SendRunReportError()
	End If
	
	Call CloseAndCleanup()
	
%>
<script language="javascript">
<!--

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
	
'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_F()
	call csClsPGSTATUS()
'☆☆☆　Satus表示　☆☆☆☆

	afOpenRpt = true

end function


Sub	asSet_DownLoadFile
'************************************************************************
'*  関数名　　: asSet_DownLoadFile 
'*  版数　　　: 001
'*  機能概要　: ﾀﾞｳﾝﾛｰﾄﾞﾌｧｲﾙの取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2011/04/15 Ver 001 版数を001とする  by oisi
'************************************************************************
Dim xIdx
Dim xJdx
Dim xName
Dim xTableName
Dim xHed
Dim xSql
Dim xCsv
Dim xDlData()
Dim xCnt
Dim xRow
Dim xCol

Dim xDelete
Dim xFrom

	'未在庫データを削除
	xFrom = Empty
	xFrom = xFrom & " FROM"
	xFrom = xFrom & " SVG_物流ｾﾝﾀｰ在庫帳票_理論在庫 A"
	xFrom = xFrom & " LEFT JOIN"
	xFrom = xFrom & " SVG_物流ｾﾝﾀｰ在庫帳票_入荷予定 B"
	xFrom = xFrom & " ON  A.SESSIONID=B.SESSIONID"
	xFrom = xFrom & " AND A.作成日時=B.作成日時"
	xFrom = xFrom & " AND A.物流ｾﾝﾀｰ仕入先CD=B.物流ｾﾝﾀｰ仕入先CD"
	xFrom = xFrom & " AND A.物流ｾﾝﾀｰCD=B.物流ｾﾝﾀｰCD"
	xFrom = xFrom & " AND A.企業CD=B.企業CD"
	xFrom = xFrom & " AND A.仕入先CD=B.仕入先CD"
	xFrom = xFrom & " AND A.小口仕入先CD=B.小口仕入先CD"
	xFrom = xFrom & " AND A.企業食材CD=B.企業食材CD"
	xFrom = xFrom & " LEFT JOIN"
	xFrom = xFrom & " SVG_物流ｾﾝﾀｰ在庫帳票_入荷 C"
	xFrom = xFrom & " ON  A.SESSIONID=C.SESSIONID"
	xFrom = xFrom & " AND A.作成日時=C.作成日時"
	xFrom = xFrom & " AND A.物流ｾﾝﾀｰ仕入先CD=C.物流ｾﾝﾀｰ仕入先CD"
	xFrom = xFrom & " AND A.物流ｾﾝﾀｰCD=C.物流ｾﾝﾀｰCD"
	xFrom = xFrom & " AND A.企業CD=C.企業CD"
	xFrom = xFrom & " AND A.仕入先CD=C.仕入先CD"
	xFrom = xFrom & " AND A.小口仕入先CD=C.小口仕入先CD"
	xFrom = xFrom & " AND A.企業食材CD=C.企業食材CD"
	xFrom = xFrom & " LEFT JOIN"
	xFrom = xFrom & " SVG_物流ｾﾝﾀｰ在庫帳票_出荷 D"
	xFrom = xFrom & " ON  A.SESSIONID=D.SESSIONID"
	xFrom = xFrom & " AND A.作成日時=D.作成日時"
	xFrom = xFrom & " AND A.物流ｾﾝﾀｰ仕入先CD=D.物流ｾﾝﾀｰ仕入先CD"
	xFrom = xFrom & " AND A.物流ｾﾝﾀｰCD=D.物流ｾﾝﾀｰCD"
	xFrom = xFrom & " AND A.企業CD=D.企業CD"
	xFrom = xFrom & " AND A.仕入先CD=D.仕入先CD"
	xFrom = xFrom & " AND A.小口仕入先CD=D.小口仕入先CD"
	xFrom = xFrom & " AND A.企業食材CD=D.企業食材CD"
	xFrom = xFrom & " LEFT JOIN"
	xFrom = xFrom & " SVG_物流ｾﾝﾀｰ在庫帳票_伝なし他 E"
	xFrom = xFrom & " ON  A.SESSIONID=E.SESSIONID"
	xFrom = xFrom & " AND A.作成日時=E.作成日時"
	xFrom = xFrom & " AND A.物流ｾﾝﾀｰ仕入先CD=E.物流ｾﾝﾀｰ仕入先CD"
	xFrom = xFrom & " AND A.物流ｾﾝﾀｰCD=E.物流ｾﾝﾀｰCD"
	xFrom = xFrom & " AND A.企業CD=E.企業CD"
	xFrom = xFrom & " AND A.仕入先CD=E.仕入先CD"
	xFrom = xFrom & " AND A.小口仕入先CD=E.小口仕入先CD"
	xFrom = xFrom & " AND A.企業食材CD=E.企業食材CD"
	xFrom = xFrom & " LEFT JOIN"
	xFrom = xFrom & " SVG_物流ｾﾝﾀｰ在庫帳票_実在庫 F"
	xFrom = xFrom & " ON  A.SESSIONID=F.SESSIONID"
	xFrom = xFrom & " AND A.作成日時=F.作成日時"
	xFrom = xFrom & " AND A.物流ｾﾝﾀｰ仕入先CD=F.物流ｾﾝﾀｰ仕入先CD"
	xFrom = xFrom & " AND A.物流ｾﾝﾀｰCD=F.物流ｾﾝﾀｰCD"
	xFrom = xFrom & " AND A.企業CD=F.企業CD"
	xFrom = xFrom & " AND A.仕入先CD=F.仕入先CD"
	xFrom = xFrom & " AND A.小口仕入先CD=F.小口仕入先CD"
	xFrom = xFrom & " AND A.企業食材CD=F.企業食材CD"
	xFrom = xFrom & " LEFT JOIN"
	xFrom = xFrom & " SVG_物流ｾﾝﾀｰ在庫帳票_差異 G"
	xFrom = xFrom & " ON  A.SESSIONID=G.SESSIONID"
	xFrom = xFrom & " AND A.作成日時=G.作成日時"
	xFrom = xFrom & " AND A.物流ｾﾝﾀｰ仕入先CD=G.物流ｾﾝﾀｰ仕入先CD"
	xFrom = xFrom & " AND A.物流ｾﾝﾀｰCD=G.物流ｾﾝﾀｰCD"
	xFrom = xFrom & " AND A.企業CD=G.企業CD"
	xFrom = xFrom & " AND A.仕入先CD=G.仕入先CD"
	xFrom = xFrom & " AND A.小口仕入先CD=G.小口仕入先CD"
	xFrom = xFrom & " AND A.企業食材CD=G.企業食材CD"
	xFrom = xFrom & " WHERE"
	xFrom = xFrom & " A.SESSIONID='" & agstrSessionID & "'"
	xFrom = xFrom & " AND A.作成日時='" & agstrSysDate & "'"
	
	'DELETE文作成
	xDelete = Empty
	xDelete = xDelete & " DELETE FROM"
	xDelete = xDelete & " SVG_物流ｾﾝﾀｰ在庫帳票_理論在庫"
	xDelete = xDelete & " WHERE"
	xDelete = xDelete & "		SESSIONID='" & agstrSessionID & "'"
	xDelete = xDelete & " AND 作成日時='" & agstrSysDate & "'"
	xDelete = xDelete & " AND 企業食材CD IN ("
	xDelete = xDelete & " SELECT A.企業食材CD"
	'SQL結合
	xDelete = xDelete & xFrom
	xDelete = xDelete & " AND A.前月理論残 = 0"
	xDelete = xDelete & " AND B.SESSIONID IS NULL"
	xDelete = xDelete & " AND C.SESSIONID IS NULL"
	xDelete = xDelete & " AND D.SESSIONID IS NULL"
	xDelete = xDelete & " AND E.SESSIONID IS NULL"
	xDelete = xDelete & " AND F.SESSIONID IS NULL"
	xDelete = xDelete & " )"
	'2011/06/30 add by doi
	xDelete = xDelete & " AND 物流ｾﾝﾀｰCD IN ("
	xDelete = xDelete & " SELECT A.物流ｾﾝﾀｰCD"
	'SQL結合
	xDelete = xDelete & xFrom
	xDelete = xDelete & " AND A.前月理論残 = 0"
	xDelete = xDelete & " AND B.SESSIONID IS NULL"
	xDelete = xDelete & " AND C.SESSIONID IS NULL"
	xDelete = xDelete & " AND D.SESSIONID IS NULL"
	xDelete = xDelete & " AND E.SESSIONID IS NULL"
	xDelete = xDelete & " AND F.SESSIONID IS NULL"
	xDelete = xDelete & " )"
	
	'未在庫データを削除
	objconn.commandTimeOut=60
	objconn.execute xDelete

	if err<>0 then
		call csOutputLogTxt(Err.Number,"afMkWkData(crw.asp):" & Err.Description & "【SQL】" & xDelete, "Error", agstrProcId)
		agintError = SQL_NG
		exit sub
	end if
	
	'CSVヘッダ作成
	xHed = Empty
	xHed = xHed & "対象期間,物流ｾﾝﾀｰｺｰﾄﾞ,物流ｾﾝﾀｰ名,仕入先ｺｰﾄﾞ,仕入先名,食材ｺｰﾄﾞ"
	xHed = xHed & ",食材名【規格】,単位,前月理論算,表示内容ｺｰﾄﾞ,表示内容"
	for xIdx = 0 to agintTaishoCount - 1
		xHed = xHed & "," & Mid(CStr(DateAdd("d",xIdx,agintTaishoDate)),6,2) & "/" & Mid(CStr(DateAdd("d",xIdx,agintTaishoDate)),9,2)
	Next
	
'ここまで
	xSql = Empty
	for xJdx = 1 to 7
		select case xJdx
		case HYOJICD_NYUKAYOTEI
			xName = "入荷予定"
		case HYOJICD_NYUKA
			xName = "入荷"
		case HYOJICD_SHUKKA
			xName = "出荷"
		case HYOJICD_DENNASHI
			xName = "伝なし他"
		case HYOJICD_JITSUZAIKO
			xName = "実在庫"
		case HYOJICD_RIRONZAIKO
			xName = "理論在庫"
		case HYOJICD_SAI
			xName = "差異"
		end select
		xTableName = "SVG_物流ｾﾝﾀｰ在庫帳票_" & xName
		if xJdx >= 2 then
			xSql = xSql & " UNION ALL"
		end if
		xSql = xSql & " SELECT"
		xSql = xSql & " 理論在庫.在庫年月,理論在庫.物流ｾﾝﾀｰCD,理論在庫.物流ｾﾝﾀｰ名称"
		xSql = xSql & ",理論在庫.仕入先CD,理論在庫.小口仕入先CD,理論在庫.仕入先名称,理論在庫.小口仕入先名称"
		xSql = xSql & ",理論在庫.企業食材CD,理論在庫.食材名,理論在庫.単価単位,理論在庫.前月理論残," & xJdx & " AS 表示内容CD"
		If xJdx = HYOJICD_DENNASHI Then
			xSql = xSql & ",'伝なし出荷' AS 表示内容"
		Else
			xSql = xSql & ",'" & xName & "' AS 表示内容"
		End If
		for xIdx = 0 to 30
			xSql = xSql & "," & xTableName & "." & xName & "数量" & right("0" & (xIdx + 1),2) & " AS 数量" & right("0" & (xIdx + 1),2)
		next
		xSql = xSql & ",(CASE WHEN " & xTableName & ".仕入先CD=0 AND " & xTableName & ".小口仕入先CD=0 THEN 1 ELSE 0 END) AS 仕入先ﾌﾗｸﾞ"
		xSql = xSql & " FROM " & xTableName
		xSql = xSql & " INNER JOIN SVG_物流ｾﾝﾀｰ在庫帳票_理論在庫 理論在庫"
		xSql = xSql & " ON  " & xTableName & ".SESSIONID=理論在庫.SESSIONID"
		xSql = xSql & " AND " & xTableName & ".作成日時=理論在庫.作成日時"
		xSql = xSql & " AND " & xTableName & ".物流ｾﾝﾀｰ仕入先CD=理論在庫.物流ｾﾝﾀｰ仕入先CD"
		xSql = xSql & " AND " & xTableName & ".物流ｾﾝﾀｰCD=理論在庫.物流ｾﾝﾀｰCD"
		xSql = xSql & " AND " & xTableName & ".企業CD=理論在庫.企業CD"
		xSql = xSql & " AND " & xTableName & ".仕入先CD=理論在庫.仕入先CD"
		xSql = xSql & " AND " & xTableName & ".小口仕入先CD=理論在庫.小口仕入先CD"
		xSql = xSql & " AND " & xTableName & ".企業食材CD=理論在庫.企業食材CD"
		xSql = xSql & " LEFT JOIN"
		xSql = xSql & " SVG_物流ｾﾝﾀｰ在庫帳票_出荷 D"
		xSql = xSql & " ON  理論在庫.SESSIONID=D.SESSIONID"
		xSql = xSql & " AND 理論在庫.作成日時=D.作成日時"
		xSql = xSql & " AND 理論在庫.物流ｾﾝﾀｰ仕入先CD=D.物流ｾﾝﾀｰ仕入先CD"
		xSql = xSql & " AND 理論在庫.物流ｾﾝﾀｰCD=D.物流ｾﾝﾀｰCD"
		xSql = xSql & " AND 理論在庫.企業CD=D.企業CD"
		xSql = xSql & " AND 理論在庫.仕入先CD=D.仕入先CD"
		xSql = xSql & " AND 理論在庫.小口仕入先CD=D.小口仕入先CD"
		xSql = xSql & " AND 理論在庫.企業食材CD=D.企業食材CD"
		xSql = xSql & " WHERE " & xTableName & ".SESSIONID = '" & agstrSessionID & "'"
		xSql = xSql & " AND " & xTableName & ".作成日時 = '" & agstrSysDate & "'"
		If CStr(agintShiboriFlg) = "2" Or CStr(agintShiboriFlg) = "3" Or CStr(agintShiboriFlg) = "4" Then
			xSql = xSql & " AND 理論在庫.出力ﾌﾗｸﾞ=1"
		End If
	next
	xSql = xSql & " ORDER BY"
	xSql = xSql & " 2"		'物流ｾﾝﾀｰCD
	xSql = xSql & ",45"		'仕入先ﾌﾗｸﾞ
	xSql = xSql & ",5"		'小口仕入先CD
	xSql = xSql & ",4"		'仕入先CD
	xSql = xSql & ",8"		'企業食材CD
	xSql = xSql & ",12"		'表示内容CD
	
	select case cfMkArraySearchData(xSql,xCnt,xDlData,True)
	case SQL_DATA_NONE
	'データ無し処理 
		call asErrorHTML(SQL_DATA_NONE)
		exit sub
	case SQL_NG
	'エラー
		call asErrorHTML(SQL_NG)
		exit sub
	case else
	end select
	
    'ﾀﾞｳﾝﾛｰﾄﾞ
	Response.Expires = 0
	Response.Buffer = true
    Response.Clear
    
	Response.AddHeader "Content-Disposition","filename=zaikodata.csv"
	Response.AddHeader "Content-Type", "text/csv; charset=iso-8859-1"
	Response.ContentType = "application/x-download"
	
	'ﾃﾞｰﾀｸﾘｱ
	xCsv = ""
	'ﾍｯﾀﾞｰｾｯﾄ
    xCsv = xHed & VbNewLine
	
	'ｶｳﾝﾀ初期化
    For xRow=0 To UBound(xDlData,2)
		For xCol = 0 To UBound(xDlData)-1
			Select Case xCol
			Case 0
				'1列目
				'xCsv = xCsv & """" & xDlData(xCol,xRow) & """"
				xCsv = xCsv & """" & agintTaishoDate & "～" & agintTaishoTo & """"
			Case 3
				'仕入先CD
				If CStr(xDlData(xCol,xRow)) <> "0" Then
					xCsv = xCsv & ",""" & xDlData(xCol,xRow) & """"
				End If
			Case 4
				'小口仕入先CD
				If CStr(xDlData(xCol,xRow)) <> "0" Then
					xCsv = xCsv & ",""" & xDlData(xCol,xRow) & """"
				End If
				If CStr(xDlData(3,xRow)) = "0" And CStr(xDlData(4,xRow)) = "0" Then
					xCsv = xCsv & ",""" & 0 & """"
				End If
			Case 5
				'仕入先名称
				If Not IsNull(xDlData(xCol,xRow)) Then
					xCsv = xCsv & ",""" & xDlData(xCol,xRow) & """"
				End If
			Case 6
				'小口仕入先名称
				If Not IsNull(xDlData(xCol,xRow)) Then
					xCsv = xCsv & ",""" & xDlData(xCol,xRow) & """"
				End If
				If IsNull(xDlData(5,xRow)) And IsNull(xDlData(6,xRow)) Then
					xCsv = xCsv & ",""小口仕入先設定なし"""
				End If
			Case 7
				'食材CD
				xCsv = xCsv & ",""[" & xDlData(xCol,xRow) & "]"""
			Case 11
				'表示内容名称
				If xJdx = HYOJICD_DENNASHI Then
					xCsv = xCsv & ",""伝なし出荷"""
				Else
					xCsv = xCsv & ",""" & xDlData(xCol,xRow) & """"
				End If
			Case 41,42,43
				'29日,30日,31日
				If agintTaishoCount >= xCol-12 Then
					xCsv = xCsv & ",""" & xDlData(xCol,xRow) & """"
				End if
			Case Else
				'その他
				xCsv = xCsv & ",""" & xDlData(xCol,xRow) & """"
			End Select
        Next
        xCsv = xCsv & VbNewLine
	    Response.Write xCsv
	    Response.flush
		xCsv=""
    Next
    
	Response.End
	
End Sub


Sub asErrorHTML(pError)
'************************************************************************
'*  関数名　　: Sub asErrorHTML() 
'*  版数　　　: 001
'*  機能概要　: DBエラー時のHTML文作成
'*  引数　　　: pError(IN):SQL_DATA_NONE･･･ﾃﾞｰﾀ無し・ELSE･･･ﾃﾞｰﾀﾍﾞｰｽｴﾗｰ
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2011/04/07 Rev 11.4.7 新規作成  by oisi
'************************************************************************
Dim xMsg  'エラーメッセージ
	
	'エラー分別
	select case pError
	case SQL_DATA_NONE
		xMsg = "検索データはありませんでした"
		'操作監視履歴(検索終了)
		if PG_KANSHI="ON" then
			call cfSrchWriteEndLog(false,agstrSysDate)
		end if
	case else
		xMsg = "処理がタイムアウトになりました。<br>時間をおいて再度実行してください"
	end select
	if apEditFlg = "1" then
'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_F()
	call csClsPGSTATUS()	
'☆☆☆　Satus表示　☆☆☆☆
	end if
	
	'HTML作成
%>
<body onload="ajPrevOn();">
	<table border="0" cellspacing="0" cellpadding="0" align="center" height="100%" width="100%">
	<tr align="center">
		<td nowrap align="center">
			<center>
				<font color="red"><strong><% = xMsg%><strong></font>
				<form target="RptFrame" id=form1 name=form1>
				<%If apEditFlg = 1 Then%>
					<input type="button" value="閉じる" style="height:25px; width:80px" onclick="asCloseWin();" id=button1 name=button1>
				<%Else%>
					<input type="button" value="戻る" style="height:25px; width:80px" onclick="asReturnWin();" id=button1 name=button1>
				<%End If%>
					<input type="hidden" id="phase" name="phase">
				</form>
			</center>
	</td></tr>
	</table>
</body>
</html>
	
<%
end sub
%>

