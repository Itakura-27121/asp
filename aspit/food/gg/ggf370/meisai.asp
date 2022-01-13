<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/dispStatus.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp"-->
<!--#INCLUDE FILE="../../common/fccommon.asp"-->

<%
'レポート用変数
Dim rptServer
Dim fName
Dim bRunSuccess
Dim bHeaderAdded
Dim iWhichRpt

'************************************************************************
'*  ファイル名	: meisai.asp
'*  機能概要	: 明細画面を表示
'*  備考		:
'*  更新履歴	: Rev 11.3.31 新規作成  by 宮本
'*          　  : Rev 16.2.22 ﾘｰﾄﾞﾀｲﾑ変更時の更新にてﾘｰﾄﾞﾀｲﾑ違いのデータが存在するとエラーになる不具合対応（ﾘｰﾄﾞﾀｲﾑをｷｰ項目に追加） by 高木
'*              : Rev 20.8.12  No.156 イートアンド様ホールディングス化に伴う分社化対応（s-1067） by 松尾
'*              : Rev 22.1.4 No.265 ASPIT売上・在庫棚卸・損益機能のマルチブラウザ対応（優先度：中）（s-1126） by 井上
'************************************************************************
%>

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = GG_STYLESHEET %>">

<script Language="JavaScript">
<!--

//ブラウザの戻るボタンを無効化
history.forward();

function ajPrevOn_Cyohyo(){
    parent.fraCommand.imgKensaku.removeAttribute("disabled");
	parent.fraCommand.imgKensaku.src="../images/kensakukaishi.gif";
	parent.fraCommand.imgPreview.removeAttribute("disabled");
	parent.fraCommand.imgPreview.src="../images/preview.gif";
	parent.fraCommand.imgDownLoad.removeAttribute("disabled");
	parent.fraCommand.imgDownLoad.src="../images/downLoad.gif";
}
function afBackNext()
{
	document.frmMeisai.action='meisai.asp?hidEditFlg=4';
	frmMeisai.submit();
}
function afUpdateMsg()
{
	if (confirm("更新しますか？")==false){
		return false;
	}else{
	    frmMeisai.btnUpdate.setAttribute("disabled", true);
		return true;
	}
}

//検索実行後のコマンド画面の変更処理(検索データ有り)
function CommandRedrawOK()
{
	parent.fraCommand.location.href="command.asp?hidCommandPhase=1";
}
//検索実行後のコマンド画面の変更処理(検索データ無し)
function CommandRedrawNone()
{
	parent.fraCommand.location.href="command.asp?hidCommandPhase=0";
}


//-->
</script>
<%Call csGetCookie%>
</head>

<%
	'物流センター利用企業CD
	Const P_CON_BUTSURYU_KIGYO_CODE = "92005000"
	'■変数宣言
	Dim apintError			'ｴﾗｰ処理ｺｰﾄﾞ
	Dim agstrWKTblData()	'WKデータ
	Dim agintRcdNum			'レコードナンバー
	Dim aglngTotalData		'検索データ総数
	Dim agstrTblData()		'検索結果データ
	Dim agblnResultFlg		'検索結果フラグ
	Dim agintHyoujiKensu	'検索結果の1ページ表示件数
	Dim agintKensakuHoukou	'検索方向
	Dim apstrSysDate		'検索押下時の日付
	Dim agstrSessionID		'セッションID
	Dim apstrOutputDate		'ｼｽﾃﾑ日付
	'前画面からの引継ぎ値
	Dim agRecCnt					'明細表示件数
	Dim aglngKigyoCd				'企業CD
	Dim agintComType				'利用区分
	Dim aglngButsuShiireCd			'物流ｾﾝﾀｰ仕入先CD
	Dim aglngButsuCd				'物流ｾﾝﾀｰCD
	Dim agintNyuryoku				'入力区分
	Dim agstrNyusyukko				'入出庫区分
	Dim agstrIdoButsuShiireCdCsv	'移動先物流ｾﾝﾀｰ仕入先CD(CSV)
	Dim aglngIdoButsuCdCsv			'移動先物流ｾﾝﾀｰCD(CSV)
	Dim aglngShiireCd				'仕入先CD
	Dim agintShiireKbn				'仕入先区分
	Dim aglngToriShiireCd			'取扱商品グループ仕入先CD
	Dim agstrToriButsuCd			'取扱商品グループ物流センターCD
	Dim aglngToriShiwakeCd			'取扱商品グループ仕分グループCD
	'Dim aglngLocShiireCd			'ﾛｹｰｼｮﾝ仕入先CD
	Dim agstrLocEigyoCd				'ﾛｹｰｼｮﾝ営業所CD
	'Dim aglngLocTana				'棚番
	Dim agstrDaibunruiCd			'大分類CD
	Dim agstrFoodCdFrom				'食材CD_FROM
	Dim agstrFoodTo					'食材CD_TO
	Dim agstrFoodName				'食材名称
	Dim agintHyoujiJouken			'表示条件
	Dim agintEditFlg				'表示方法
	Dim agintOrder					'表示順
	Dim agstrTaisyoYMD				'対象年月日(YYYY/MM/DD)
	Dim agstrTaisyoYM				'対象年月(YYYY/MM)
	Dim agstrTaisyoD				'対象年月(DD)
	Dim agstrTaisyoYMFlg
	Dim agRowSpanCnt				'移動選択時のﾛｳｽﾊﾟﾝ（移動物流ｾﾝﾀｰ数）

	'メイン
	Call Main

Sub Main()
'************************************************************************
'*  関数名　　: sub Main()
'*  機能概要　: メイン処理
'*  引数　　　: 無し
'*  戻り値　　: 
'*  備考　　　:
'*  更新履歴　: Rev 11.3.31 新規作成  by 宮本
'************************************************************************
	
	'セッションチェック
	If Not cfSessionChk Then Exit Sub
	
	'変数にセット
	Call asDataSet
	
	If (agintEditFlg <> 1) And agintEditFlg <> 4 Then
		'検索、SVF、CSVの場合はシステム日付
		apstrSysDate = cfSetDatetime()
	Else
		'作成日付
		apstrSysDate = Request("hidSysDate")
	End If
	
	'セッションID
	agstrSessionID	= Request("hidSessionID")
	'システム日付取得(yyyy/mm/dd)
	apstrOutputDate = cfSetDatetime()
	
	If agintEditFlg <> 3 Then
	'「ﾀﾞｳﾝﾛｰﾄﾞ」押下時はステータスバーは表示しない
	'☆☆☆　Satus表示　☆☆☆☆
		apcntStatus=20
		Call csSetPGSTATUS_H()
	'☆☆☆　Satus表示　☆☆☆☆
	End If
	
	'DB接続
	Call cfConnectDatabase

	'操作監視履歴(検索開始)
	If PG_KANSHI="ON" Then
		Call cfSrchWriteLog(False, apstrOutputDate)
	End If
	
	Select Case agintEditFlg
		Case 0	'「検索」押下時
			'ワークデータ作成
			If Not afWkZaikoData() Then
				Call cfCloseDatabase
				Call asErrorHTML_DATA()
				Exit Sub
			End if						
			
			'結果表示
			Call asEditHTML
		
		Case 1	'「更新」押下時
			'ワークデータ更新
			If Not afWkUpdate_Upd() Then
				Call cfCloseDatabase
				Call asErrorHTML_DATA()
				Exit Sub
			End If			
		
			'「ﾃｰﾌﾞﾙ」更新
			If Not afUpdate() Then
				Call cfCloseDatabase
				Call asErrorHTML_DATA()
				Exit Sub
			End If
		
			'☆☆☆　Satus表示　☆☆☆☆
			Call csSetPGSTATUS_F()
			Call csClsPGSTATUS()
			'☆☆☆　Satus表示　☆☆☆☆

			'更新終了のHTML表示
			Call asMsgHTML("更新が終了しました","")
			
			
		Case 2	'「プレビュー」押下時
			'ワークデータ作成
			If Not afWkSVFZaikoData() Then
				Call cfCloseDatabase
				Call asErrorHTML_DATA()
				Exit Sub
			End if					
			
			'帳票表示
			If Not afReportHTML() Then
				Call cfCloseDatabase
				Call asErrorHTML_DATA()
				Exit Sub
			End If
		
		Case 3	'「ﾀﾞｳﾝﾛｰﾄﾞ」押下時
			'ダウンロード実行
			If Not asSet_DownLoadFile() Then
				Call cfCloseDatabase
				Call asErrorHTML_DATA()
				Exit Sub
			End If
			
		Case 4	'「前へ、次へ、変更時」
			'ワークデータ更新
			If Not afWkUpdate() Then
				Call cfCloseDatabase
				Call asErrorHTML_DATA()
				Exit Sub
			End if
			
			'結果表示
			Call asEditHTML
						
	End Select
	
	'DB接続解除
	Call cfCloseDatabase
	
	'操作監視履歴(検索終了)
	If PG_KANSHI="ON" Then
		Call cfSrchWriteEndLog(True, apstrOutputDate)
	End If

End Sub
%>


<%
Sub asDataSet()
'************************************************************************
'*  関数名　　: Sub asDataSet() 
'*  版数　　　: 11.3.31
'*  機能概要　: 変数に項目の値をセットする
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2011/03/31 Rev 11.3.31 新規作成  by 宮本
'************************************************************************
	Dim xIdx
	Dim xarrIdousaki

	'前画面からの引継ぎ値を取得
	aglngKigyoCd       = CLng(Trim(CStr(Request("hidKigyoCd"))))
	agintComType       = CInt(Trim(CStr(Request("hidComType"))))
	agstrTaisyoYMD     = Request("TaisyoFrom_Year") & "/" & right("00" & Request("TaisyoFrom_Month"),2) & "/" & right("00" & Request("TaisyoFrom_Day"),2)
	agstrTaisyoYM      = Request("TaisyoFrom_Year") & "/" & right("00" & Request("TaisyoFrom_Month"),2)
	agstrTaisyoD       = right("00" & Request("TaisyoFrom_Day"),2)
	agstrTaisyoYMFlg   = Trim(CStr(Request("hidDayOnOffFlg")))
	aglngButsuShiireCd = CLng(Left(Request("selButsuryu"), 8))
	aglngButsuCd       = CLng(Mid(Request("selButsuryu"), 9, 4))
	agintNyuryoku = CInt(Trim(CStr(Request("hidNyuryoku"))))
	If agintNyuryoku = 2 Or agintNyuryoku = 3 Then 
		'入力区分が入庫と出庫の場合
		agstrNyusyukko = Trim(CStr(Request("selNyusyukko")))
	Else
		'入力区分が在庫と移動の場合
		agstrNyusyukko = 1
	End If
	
	'移動先物流ｾﾝﾀｰCD
	If Trim(CStr(Request("selIdousaki"))) <> "" Then
		'移動先物流ｾﾝﾀｰCD解体作業（仕入先CD+物流ｾﾝﾀｰCD）
		xarrIdousaki = Split(Trim(CStr(Request("selIdousaki"))),",")
		for xIdx=0 to Ubound(xarrIdousaki,1)
			'一旦配列に入れ、仕入先CDを取り出し、CSV形式にする
			if xIdx = 0 then
				agstrIdoButsuShiireCdCsv = Left(Ltrim(xarrIdousaki(xIdx)),8)
				aglngIdoButsuCdCsv = Mid(Ltrim(xarrIdousaki(xIdx)),9,4)
			else
				agstrIdoButsuShiireCdCsv = agstrIdoButsuShiireCdCsv & "," & Left(Ltrim(xarrIdousaki(xIdx)),8)
				aglngIdoButsuCdCsv = aglngIdoButsuCdCsv & "," & Mid(Ltrim(xarrIdousaki(xIdx)),9,4)
			end if
			'明細表示時に使用するﾛｳｽﾊﾟﾝ
			agRowSpanCnt = xIdx+1
		next
	Else
		agstrIdoButsuShiireCdCsv = Trim(CStr(Request("selIdousaki")))
	End If
	
	If Trim(CStr(Request("selShiiresaki"))) <> "NOSELECT" then
		'仕入先以外
		If agintComType <> CInt(CON_SIIRE) then
			aglngShiireCd  = CLng(Mid(Request("selShiiresaki"),2,8))
			agintShiireKbn = CInt(Left(Request("selShiiresaki"),1))
		else
			'仕入先CD
			aglngShiireCd = aglngKigyoCd
		end if
	Else
		aglngShiireCd = Trim(CStr(Request("selShiiresaki")))
	End If
	
	If Trim(CStr(Request("selToriatsukai"))) <> "NOSELECT" then
		aglngToriShiireCd = CLng(Left(Request("selToriatsukai"),8))
		agstrToriButsuCd  = CLng(Mid(Request("selToriatsukai"),9,4))
		aglngToriShiwakeCd     = CLng(Mid(Request("selToriatsukai"),13,4))
	Else
		aglngToriShiwakeCd = Trim(CStr(Request("selToriatsukai")))
	End If
	
	If Trim(CStr(Request("selLocation"))) <> "NOSELECT" then
		'aglngLocShiireCd = CLng(Left(Request("selLocation"),8))
		agstrLocEigyoCd  = CLng(Mid(Request("selLocation"),9,3))
		'aglngLocTana     = CLng(Mid(Request("selLocation"),12,4))
	Else
		agstrLocEigyoCd = Trim(CStr(Request("selLocation")))
	End If

	agstrDaibunruiCd  = Trim(CStr(Request("selDaibunrui")))
	agstrFoodCdFrom   = Trim(CStr(Request("txtSyokuFrom")))
	agstrFoodTo       = Trim(CStr(Request("txtSyokuTo")))
	agstrFoodName     = Trim(CStr(Request("txtSyokuNm")))
	agintHyoujiJouken = CInt(Trim(CStr(Request("radHyoujiJouken"))))
	agintOrder        = CInt(Trim(CStr(Request("radOrder"))))
	agintEditFlg      = 2
	If Trim(CStr(Request("hidEditFlg"))) <> "" Then
		agintEditFlg = CInt(Trim(CStr(Request("hidEditFlg"))))
	End If
	agintHyoujiKensu  = 15
	If Request("hidHyoujiKensu") <> "" Then
		agintHyoujiKensu = CInt(Trim(CStr(Request("hidHyoujiKensu"))))
	End If
	agintRcdNum = Request("hidRcdNumber")
	agintKensakuHoukou = 0
	If Trim(CStr(Request("hidKensakuHoukou"))) <> ""  Then
		agintKensakuHoukou = CInt(Trim(CStr(Request("hidKensakuHoukou"))))
	End If
	
End Sub
%>

<%
Function afWkZaikoData()
'************************************************************************
'*  関数名　　: function afWkZaikoData() 
'*  版数　　　: 11.3.31
'*  機能概要　: WKデータ作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴  : 2011/03/31 Rev 11.3.31 新規作成  by 宮本
'*            : Rev 20.8.12  No.156 イートアンド様ホールディングス化に伴う分社化対応（s-1067） by 松尾
'************************************************************************
	Dim xSql			'SQL文字列
	        
On Error Resume Next

	objConn.Begintrans

	'■ DELETE
	xSql = ""
	xSql = xSql & "DELETE"
	xSql = xSql & "  FROM WG_物流ｾﾝﾀｰ在庫入力"
	xSql = xSql & " WHERE SESSIONID = '" & agstrSessionID & "'"
	xSql = xSql & "   AND 作成日時 <= '" & apstrSysDate & "'"
	'SQL実行
	objconn.execute xSql
	If err <> 0 Then
		objConn.RollbackTrans
		Call csOutputLogTxt(err.number, "afWkZaikoData(DELETE):" & err.Description, "Error", "ggf370")
		Call asMsgHTML("更新に失敗しました","")
		Exit Function
	End If
	
	'■ INSERT
	xSql = ""
	xSql = xSql & "INSERT INTO WG_物流ｾﾝﾀｰ在庫入力"
	xSql = xSql & "     ( SESSIONID"
	xSql = xSql & "     , 作成日時"
	xSql = xSql & "     , 物流ｾﾝﾀｰ仕入先CD"
	xSql = xSql & "     , 物流ｾﾝﾀｰCD"
	xSql = xSql & "     , 企業CD"
	xSql = xSql & "     , 仕入先CD"
	xSql = xSql & "     , 小口仕入先CD"
	xSql = xSql & "     , 仕入先名称"
	xSql = xSql & "     , 対象年月日"
	xSql = xSql & "     , 入力区分"
	xSql = xSql & "     , 入出庫区分"
	xSql = xSql & "     , 企業食材CD"
	xSql = xSql & "     , 企業食材名称"
	xSql = xSql & "     , 規格"
	xSql = xSql & "     , 単価単位"
	xSql = xSql & "     , 理論在庫"
	xSql = xSql & "     , 数量"
	xSql = xSql & "     , 移動元ID"
	xSql = xSql & "     , 移動先ID"
	xSql = xSql & "     , 移動先物流ｾﾝﾀｰCD"
	xSql = xSql & "     , 移動先物流ｾﾝﾀｰ名"
	xSql = xSql & "     , 旧移動数量"
	xSql = xSql & "     , 新移動数量"
	xSql = xSql & "     , ﾘｰﾄﾞﾀｲﾑ"
	xSql = xSql & "     , 新ﾘｰﾄﾞﾀｲﾑ"
	xSql = xSql & "     , ﾒﾓ"
	xSql = xSql & "     ) "
	xSql = xSql & "SELECT DISTINCT"
	xSql = xSql & "       '" & agstrSessionID & "'"
	xSql = xSql & "     , '" & apstrSysDate & "'"
	xSql = xSql & "     , M_物流ｾﾝﾀｰ取扱商品.物流ｾﾝﾀｰ仕入先CD"
	xSql = xSql & "     , '" & aglngButsuCd & "'"
	xSql = xSql & "     , M_物流ｾﾝﾀｰ取扱商品.企業CD"	'2011/06/10 edit by doi
	xSql = xSql & "     , (CASE WHEN M_小口仕入先商品関連付け.小口仕入先CD IS NOT NULL THEN 0 ELSE M_物流ｾﾝﾀｰ取扱商品.仕入先CD END) AS 仕入先CD"
	xSql = xSql & "     , ISNULL(M_小口仕入先商品関連付け.小口仕入先CD,0) AS 小口仕入先CD"
	xSql = xSql & "     , (CASE WHEN M_小口仕入先商品関連付け.小口仕入先CD IS NULL OR M_小口仕入先商品関連付け.小口仕入先CD = 0 THEN M_企業仕入先.仕入先略称 ELSE M_小口仕入先商品関連付け.小口仕入先名称 END) AS 仕入先名称"
	xSql = xSql & "     , '" & agstrTaisyoYMD & "'"
	xSql = xSql & "     , '" & agintNyuryoku & "'"
	xSql = xSql & "     , " & agstrNyusyukko
	xSql = xSql & "     , M_業者企業食材.企業食材CD"
	xSql = xSql & "     , M_業者企業食材.企業食材名称"
	xSql = xSql & "     , M_業者企業食材.規格"
	xSql = xSql & "     , M_単位.単位名称"
	xSql = xSql & "     , G_物流ｾﾝﾀｰ在庫F.数量"& agstrTaisyoD &" AS 理論在庫"
	xSql = xSql & "     , G_物流ｾﾝﾀｰ在庫入力F.数量"
	xSql = xSql & "     , ISNULL(G_物流ｾﾝﾀｰ在庫入力F.ID,0) AS 移動元ID"
	xSql = xSql & "     , 0 AS 移動先ID"
	If agintNyuryoku = 4 Then
		'入力区分が移動の場合
		xSql = xSql & "     , M_物流ｾﾝﾀｰ.物流ｾﾝﾀｰCD"
		xSql = xSql & "     , M_物流ｾﾝﾀｰ.物流ｾﾝﾀｰ名称"
	Else
		xSql = xSql & "     , 0"
		xSql = xSql & "     , ''"
	End If
	If agintNyuryoku = 1 Then
		'入力区分が実在庫の場合、入力チェックのために初期表示数量を確保
		xSql = xSql & "     , G_物流ｾﾝﾀｰ在庫入力F.数量"
	Else
		xSql = xSql & "     , NULL"
	End If
	xSql = xSql & "     , NULL"
	If agintNyuryoku = 4 Then
		'入力区分が移動の場合
		xSql = xSql & "     , 1"
		xSql = xSql & "     , 1"
		xSql = xSql & "     , NULL "
	Else
		xSql = xSql & "     , NULL"
		xSql = xSql & "     , NULL"
		xSql = xSql & "     , G_物流ｾﾝﾀｰ在庫入力F.ﾒﾓ"
	End If
	xSql = xSql & "  FROM M_物流ｾﾝﾀｰ取扱商品"
	xSql = xSql & " INNER JOIN"
	xSql = xSql & "       M_業者企業食材"
	xSql = xSql & "    ON M_物流ｾﾝﾀｰ取扱商品.物流ｾﾝﾀｰ仕入先CD = M_業者企業食材.業者CD"
	xSql = xSql & "   AND M_物流ｾﾝﾀｰ取扱商品.企業CD = M_業者企業食材.企業CD"
	xSql = xSql & "   AND M_物流ｾﾝﾀｰ取扱商品.企業食材CD = M_業者企業食材.企業食材CD"
	xSql = xSql & " INNER JOIN"
	xSql = xSql & "       M_企業食材"
	xSql = xSql & "    ON M_業者企業食材.企業CD = M_企業食材.企業CD"
	xSql = xSql & "   AND M_業者企業食材.企業食材CD = M_企業食材.企業食材CD"
	xSql = xSql & "   AND M_業者企業食材.食材ID = M_企業食材.旧食材ID"
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       M_単位"
	xSql = xSql & "    ON M_業者企業食材.単価単位 = M_単位.単位CD"
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       (SELECT M_小口仕入先商品関連付け.小口仕入先CD "
	xSql = xSql & "		        , M_小口仕入先商品関連付け.企業CD "
	xSql = xSql & "		        , M_小口仕入先商品関連付け.企業食材CD "
	xSql = xSql & "		        , M_小口仕入先.小口仕入先名称 "
	xSql = xSql & "          FROM M_小口仕入先商品関連付け "
	xSql = xSql & "         INNER JOIN"
	xSql = xSql & "               M_小口仕入先"
	xSql = xSql & "            ON M_小口仕入先商品関連付け.企業CD = M_小口仕入先.企業CD"
	xSql = xSql & "           AND M_小口仕入先商品関連付け.小口仕入先CD = M_小口仕入先.小口仕入先CD"
	xSql = xSql & "       ) AS M_小口仕入先商品関連付け"
	xSql = xSql & "    ON M_物流ｾﾝﾀｰ取扱商品.企業CD = M_小口仕入先商品関連付け.企業CD"
	xSql = xSql & "   AND M_物流ｾﾝﾀｰ取扱商品.企業食材CD = M_小口仕入先商品関連付け.企業食材CD"
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       G_物流ｾﾝﾀｰ在庫入力F"
	xSql = xSql & "    ON M_物流ｾﾝﾀｰ取扱商品.物流ｾﾝﾀｰ仕入先CD = G_物流ｾﾝﾀｰ在庫入力F.物流ｾﾝﾀｰ仕入先CD"
	xSql = xSql & "   AND M_物流ｾﾝﾀｰ取扱商品.物流ｾﾝﾀｰCD = G_物流ｾﾝﾀｰ在庫入力F.物流ｾﾝﾀｰCD"
	xSql = xSql & "   AND M_物流ｾﾝﾀｰ取扱商品.企業食材CD = G_物流ｾﾝﾀｰ在庫入力F.企業食材CD"
	xSql = xSql & "	  AND G_物流ｾﾝﾀｰ在庫入力F.対象年月日 = '" & agstrTaisyoYMD & "'"
	xSql = xSql & "   AND G_物流ｾﾝﾀｰ在庫入力F.入力区分 = " & agintNyuryoku
	xSql = xSql & "   AND G_物流ｾﾝﾀｰ在庫入力F.入出庫区分 = " & agstrNyusyukko
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       G_物流ｾﾝﾀｰ在庫F"
	xSql = xSql & "    ON M_物流ｾﾝﾀｰ取扱商品.物流ｾﾝﾀｰ仕入先CD = G_物流ｾﾝﾀｰ在庫F.物流ｾﾝﾀｰ仕入先CD"
	xSql = xSql & "   AND M_物流ｾﾝﾀｰ取扱商品.物流ｾﾝﾀｰCD = G_物流ｾﾝﾀｰ在庫F.物流ｾﾝﾀｰCD"
	xSql = xSql & "   AND M_物流ｾﾝﾀｰ取扱商品.企業食材CD = G_物流ｾﾝﾀｰ在庫F.企業食材CD"
	xSql = xSql & "   AND M_物流ｾﾝﾀｰ取扱商品.企業CD = G_物流ｾﾝﾀｰ在庫F.企業CD"
	xSql = xSql & "   AND G_物流ｾﾝﾀｰ在庫F.在庫年月 = '" & agstrTaisyoYM & "'"
	xSql = xSql & "   AND G_物流ｾﾝﾀｰ在庫F.表示内容CD = 6"
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       M_企業仕入先"
	xSql = xSql & "    ON M_物流ｾﾝﾀｰ取扱商品.企業CD = M_企業仕入先.企業CD"
	xSql = xSql & "   AND M_物流ｾﾝﾀｰ取扱商品.仕入先CD = M_企業仕入先.仕入先CD"
	If agintNyuryoku = 4 Then
		'入力区分が移動の場合
		xSql = xSql & "  LEFT JOIN"
		xSql = xSql & "       M_物流ｾﾝﾀｰ"
		xSql = xSql & "    ON M_物流ｾﾝﾀｰ取扱商品.物流ｾﾝﾀｰ仕入先CD = M_物流ｾﾝﾀｰ.仕入先CD"
	End If
	If aglngToriShiwakeCd <> "NOSELECT" Then
		xSql = xSql & " INNER JOIN"
		xSql = xSql & "       (SELECT 食材CD"
		xSql = xSql & "          FROM M_仕分ｸﾞﾙｰﾌﾟ設定_物流ｾﾝﾀｰ在庫"
		xSql = xSql & "         WHERE 物流ｾﾝﾀｰ仕入先CD = " & aglngToriShiireCd
		xSql = xSql & "           AND 物流ｾﾝﾀｰCD = " & agstrToriButsuCd
		xSql = xSql & "           AND 仕分ｸﾞﾙｰﾌﾟCD = " & aglngToriShiwakeCd
		xSql = xSql & "       ) WK_仕分ｸﾞﾙｰﾌﾟ"
		xSql = xSql & "    ON M_物流ｾﾝﾀｰ取扱商品.企業食材CD = WK_仕分ｸﾞﾙｰﾌﾟ.食材CD"
	End If
	xSql = xSql & " WHERE M_物流ｾﾝﾀｰ取扱商品.物流ｾﾝﾀｰCD =" & aglngButsuCd
	If (CInt(agintComType) = CInt(CON_SIIRE)) Then
		'仕入先ログイン時
		xSql = xSql & "   AND M_物流ｾﾝﾀｰ取扱商品.物流ｾﾝﾀｰ仕入先CD =" & aglngKigyoCd
		xSql = xSql & "   AND M_物流ｾﾝﾀｰ取扱商品.企業CD IN(SELECT DISTINCT 企業CD FROM M_物流ｾﾝﾀｰ営業所店舗関連 WHERE 仕入先CD =" & aglngKigyoCd & ")"
	ELSE
		'企業ログイン時
		If aglngKigyoCd = P_CON_BUTSURYU_KIGYO_CODE Then
			xSql = xSql & "   AND M_物流ｾﾝﾀｰ取扱商品.物流ｾﾝﾀｰ仕入先CD IN (SELECT DISTINCT 仕入先CD FROM M_物流ｾﾝﾀｰ営業所店舗関連 WHERE 企業CD IN (SELECT DISTINCT 新企業CD "
			xSql = xSql & "                                                                                                                         FROM MNT_物流ｾﾝﾀｰ利用企業CD切替 WITH(NOLOCK) "
			xSql = xSql & "                                                                                                                      ) "
			xSql = xSql & "                                              ) "
		Else
			xSql = xSql & "   AND M_物流ｾﾝﾀｰ取扱商品.物流ｾﾝﾀｰ仕入先CD IN (SELECT DISTINCT 仕入先CD FROM M_物流ｾﾝﾀｰ営業所店舗関連 WHERE 企業CD =" & aglngKigyoCd & ")"
		End If
		xSql = xSql & "   AND M_物流ｾﾝﾀｰ取扱商品.企業CD =" & aglngKigyoCd
	End If
	If (agstrFoodCdFrom <> "") Then
		'食材CD_FROM入力時
		xSql = xSql & "   AND M_業者企業食材.企業食材CD >= '" & agstrFoodCdFrom & "'"
	End If
	If (agstrFoodTo <> "") Then
		'食材CD_TO入力時
		xSql = xSql & "   AND M_業者企業食材.企業食材CD <= '" & agstrFoodTo & "'"
	End If
	If (agstrFoodName <> "") Then
		'食材名称入力時
		xSql = xSql & "   AND M_業者企業食材.企業食材名称 LIKE '%"& agstrFoodName &"%'"
	End If
	If (agstrDaibunruiCd <> "NOSELECT") Then
		'大分類CD選択時
		xSql = xSql & "   AND M_企業食材.大分類CD = " & agstrDaibunruiCd
	End If
	If (CInt(agintComType) <> CInt(CON_SIIRE) And aglngShiireCd <> "NOSELECT") Then
		'仕入先以外ログイン時
		If (agintShiireKbn = 0) Then
			'仕入先区分 = 0
			xSql = xSql & "   AND M_物流ｾﾝﾀｰ取扱商品.仕入先CD = " & aglngShiireCd
		Else
			'仕入先区分 = 1（小口仕入先）
			xSql = xSql & "   AND M_小口仕入先商品関連付け.小口仕入先CD = " & aglngShiireCd
		End If
	End If
	If (agstrLocEigyoCd <> "NOSELECT") Then
		'ﾛｹｰｼｮﾝ選択時の場合
		xSql = xSql & "   AND M_業者企業食材.業者食材CD IN (SELECT 業者食材CD FROM M_ﾛｹｰｼｮﾝ設定 WHERE 仕入先CD =" & aglngButsuShiireCd & " AND 営業所CD =" & agstrLocEigyoCd & ") "
	End If
	If (agintHyoujiJouken = 2) Then
		'表示条件=２．在庫入力済の場合
		xSql = xSql & "   AND G_物流ｾﾝﾀｰ在庫入力F.数量 IS NOT NULL "
	ElseIf (agintHyoujiJouken = 3) Then
		'表示条件=３．未入力の場合
		xSql = xSql & "   AND G_物流ｾﾝﾀｰ在庫入力F.数量 IS NULL "
	End If
	If agintNyuryoku = 4 Then
		'入力区分が移動の場合
		xSql = xSql & "   AND M_物流ｾﾝﾀｰ.仕入先CD IN("& agstrIdoButsuShiireCdCsv &") "
		xSql = xSql & "   AND M_物流ｾﾝﾀｰ.物流ｾﾝﾀｰCD IN("& aglngIdoButsuCdCsv &") "
		xSql = xSql & "   AND M_物流ｾﾝﾀｰ.物流ｾﾝﾀｰCD <> '" & aglngButsuCd & "'"
	End If
	
	'SQL実行
	objConn.EXECUTE xSql
	If err <> 0 Then
		objConn.RollbackTrans
		Call csOutputLogTxt(err.number, "afWkZaikoData(INSERT):" & err.Description & "【SQL】:" & xSql, "Error", "ggf370")
		apintError = SQL_NG
		Exit Function
	End If
	
	'入力区分が移動の場合
	if agintNyuryoku = 4 then
		
		'移動先IDを更新
		'旧移動数量を更新
		'新移動数量を更新
		'ﾘｰﾄﾞﾀｲﾑを更新
		'新ﾘｰﾄﾞﾀｲﾑを更新
		'ﾒﾓを更新
		xSql = ""
		xSql = xSql & "UPDATE WG_物流ｾﾝﾀｰ在庫入力"
		xSql = xSql & "   SET 移動先ID = G_物流ｾﾝﾀｰ移動入力F.移動先ID "
		xSql = xSql & "     , 旧移動数量 = ABS(G_物流ｾﾝﾀｰ在庫入力F.数量) "
		xSql = xSql & "     , 新移動数量 = ABS(G_物流ｾﾝﾀｰ在庫入力F.数量) "
		xSql = xSql & "     , ﾘｰﾄﾞﾀｲﾑ = G_物流ｾﾝﾀｰ在庫入力F.ﾘｰﾄﾞﾀｲﾑ "
		xSql = xSql & "     , 新ﾘｰﾄﾞﾀｲﾑ = G_物流ｾﾝﾀｰ在庫入力F.ﾘｰﾄﾞﾀｲﾑ "
		xSql = xSql & "     , ﾒﾓ = G_物流ｾﾝﾀｰ在庫入力F.ﾒﾓ "
		xSql = xSql & "  FROM G_物流ｾﾝﾀｰ在庫入力F"
		xSql = xSql & " INNER JOIN G_物流ｾﾝﾀｰ移動入力F"
		xSql = xSql & "    ON G_物流ｾﾝﾀｰ在庫入力F.ID = G_物流ｾﾝﾀｰ移動入力F.移動先ID"
		xSql = xSql & " INNER JOIN"
		xSql = xSql & "       (SELECT *"
		xSql = xSql & "		     FROM WG_物流ｾﾝﾀｰ在庫入力"
		xSql = xSql & "		    WHERE SESSIONID = '" & agstrSessionID & "'"
		xSql = xSql & "		      AND 作成日時 = '" & apstrSysDate & "'"
		xSql = xSql & "       ) AS WG_物流ｾﾝﾀｰ在庫入力"
		xSql = xSql & "    ON G_物流ｾﾝﾀｰ移動入力F.移動元ID = WG_物流ｾﾝﾀｰ在庫入力.移動元ID"
		xSql = xSql & " WHERE WG_物流ｾﾝﾀｰ在庫入力.SESSIONID = '" & agstrSessionID & "'"
		xSql = xSql & "   AND WG_物流ｾﾝﾀｰ在庫入力.作成日時 = '" & apstrSysDate & "'"
		xSql = xSql & "   AND WG_物流ｾﾝﾀｰ在庫入力.移動先物流ｾﾝﾀｰCD = G_物流ｾﾝﾀｰ在庫入力F.物流ｾﾝﾀｰCD "
		xSql = xSql & "   AND WG_物流ｾﾝﾀｰ在庫入力.移動元ID = G_物流ｾﾝﾀｰ移動入力F.移動元ID "
		'SQL実行
		objConn.EXECUTE xSql
		If err<>0 Then
			objConn.RollbackTrans
			'ﾒｯｾｰｼﾞ表示
			Call csOutputLogTxt(err.number, "afWkZaikoData(meisai.asp):" & err.Description & "【SQL】:" & xSql, "Error", "ggf370")
			apintError = SQL_NG
			Exit Function
		End If
	End If
	
	objConn.CommitTrans

	'正常終了
	afWkZaikoData = True

End Function
%>

<%
Function afWkUpdate()
'************************************************************************
'*  関数名      : Function afWkUpdate()
'*  機能概要    : ワークテーブル更新
'*  引数        : 無し
'*  戻り値      : True:成功、False:失敗
'*  備考        :
'*  更新履歴　  : Rev 11.3.31 新規作成  by 宮本
'************************************************************************
	Dim xSql	
	Dim xIdx
	Dim xCnt

'ｴﾗｰ時も次のｽﾃｯﾌﾟへ進む
On Error Resume Next
	
	afWkUpdate = False
	
	'明細件数セット
	xCnt = CInt(Request("hidMeisaiCnt"))
	If xCnt < 0 Then
		afWkUpdate = True
		Exit Function
	End If 
	
	objConn.Begintrans
	
	For xIdx = 0 To xCnt
		xSql = ""
		xSql = xSql & "UPDATE WG_物流ｾﾝﾀｰ在庫入力"
		xSql = xSql & "   SET ﾒﾓ = '"& Request("hidMemo" & xIdx) &"'"
		If agintNyuryoku <> 4 Then
			'入力区分が移動以外
			If Request("hidSuryo" & xIdx) = "" And Request("txtSuryo" & xIdx) <> "" Then
				'数量がNOTNULL⇒空白の場合
				xSql = xSql & " , 数量 = 0" 
			ElseIf Request("hidSuryo" & xIdx) = "" And Request("txtSuryo" & xIdx) = "" Then
				'数量が空白の場合
				xSql = xSql & " , 数量 = NULL" 
			Else
				xSql = xSql & " , 数量 = " & Request("hidSuryo" & xIdx)
			End If
			xSql = xSql & " , 新ﾘｰﾄﾞﾀｲﾑ = NULL"
		Else
			'入力区分が移動
			If Request("hidSuryo" & xIdx) = "" And Request("txtSuryo" & xIdx) <> "" Then
				'数量がNOTNULL⇒空白の場合
				xSql = xSql & " , 新移動数量 = 0" 
			ElseIf Request("hidSuryo" & xIdx) = "" And Request("txtSuryo" & xIdx) = "" Then
				'数量が空白の場合
				xSql = xSql & " , 新移動数量 = NULL" 
			'ElseIf (Request("cmbReadTime" & xIdx) <> "" and cint(Request("hidReadTime" & xIdx)) <> cint(Request("cmbReadTime" & xIdx))) then
				'ﾘｰﾄﾞﾀｲﾑが変更された場合
				'xSql = xSql & " , 新移動数量 = 0" 
			Else
				xSql = xSql & " , 新移動数量 = " & Request("hidSuryo" & xIdx)
			End If
			xSql = xSql & " ,新ﾘｰﾄﾞﾀｲﾑ = "& Request("hidReadTime" & xIdx)
		End If
		xSql = xSql & " WHERE ID = " & Request("txtID" & xIdx)
		'SQL実行
		objconn.execute xSql
		If err <> 0 Then
			objConn.RollbackTrans
			Call csOutputLogTxt(err.number, "afWkUpdate:" & err.Description, "Error","ggf370")
			apintError = 2
			Exit Function
		End If
		
	Next
	
	objConn.CommitTrans
	
	'正常終了
	afWkUpdate = True
	
End Function
%>

<%
Function afWkUpdate_Upd()
'************************************************************************
'*  関数名      : Function afWkUpdate_Upd()
'*  機能概要    : ワークテーブル更新（更新ボタン押下後）
'*  引数        : 無し
'*  戻り値      : True:成功、False:失敗
'*  備考        :
'*  更新履歴　  : Rev 11.3.31 新規作成  by 宮本
'************************************************************************
Dim xSql	
Dim xIdx
Dim xCnt

'ｴﾗｰ時も次のｽﾃｯﾌﾟへ進む
On Error Resume Next
	
	afWkUpdate_Upd=false
	
	objconn.BeginTrans

	'明細件数セット
	xCnt=cint(Request("hidMeisaiCnt"))
	if xCnt<0 then
		afWkUpdate=true
		exit function
	end if 
	
	for xIdx=0 to xCnt
		xSql = "UPDATE WG_物流ｾﾝﾀｰ在庫入力 SET"
		if agintNyuryoku <> 4 then
		'入力区分が移動以外
			if Request("hidSuryo" & xIdx) = "" and Request("txtSuryo" & xIdx) <> "" then
			'数量がNOTNULL⇒空白の場合
				xSql = xSql & " 数量 = 0" 
			elseif Request("hidSuryo" & xIdx) = "" and Request("txtSuryo" & xIdx) = "" then
			'数量が空白の場合
				xSql = xSql & " 数量 = NULL" 
			else
				xSql = xSql & " 数量 = " & Request("hidSuryo" & xIdx)
			end if
			xSql = xSql & " ,新ﾘｰﾄﾞﾀｲﾑ = NULL"
		else
		'入力区分が移動
			if Request("hidSuryo" & xIdx) = "" and Request("txtSuryo" & xIdx) <> "" then
			'数量がNOTNULL⇒空白の場合
				xSql = xSql & " 新移動数量 = 0" 
			elseif Request("hidSuryo" & xIdx) = "" and Request("txtSuryo" & xIdx) = "" then
			'数量が空白の場合
				xSql = xSql & " 新移動数量 = NULL" 
			else
				xSql = xSql & " 新移動数量 = " & Request("hidSuryo" & xIdx)
			end if
			xSql = xSql & " ,新ﾘｰﾄﾞﾀｲﾑ = "& Request("hidReadTime" & xIdx)
		end if
		xSql = xSql & ",ﾒﾓ = '"& Request("hidMemo" & xIdx) &"'"
		xSql = xSql & " WHERE "
		xSql = xSql &   " ID = " & Request("txtID" & xIdx)
		'SQL実行
		objconn.execute xSql
		if err<>0 then
			objConn.RollbackTrans
			call csOutputLogTxt(err.number, "afWkUpdate_Upd:" & err.Description, "Error","ggf370")
			apintError = 2
			exit function
		end if
		
	next	
	
	objConn.CommitTrans
	
	'正常終了
	afWkUpdate_Upd=true
	
End Function
%>

<%
Function afUpdate()
'************************************************************************
'*  関数名      : Function afUpdate()
'*  機能概要    : 更新処理
'*  引数        : 無し
'*  戻り値      : True:成功、False:失敗
'*  備考        :
'*  更新履歴　  : Rev 11.3.31 新規作成  by 宮本
'*          　  : Rev 16.2.22 ﾘｰﾄﾞﾀｲﾑ変更時の更新にてﾘｰﾄﾞﾀｲﾑ違いのデータが存在するとエラーになる不具合対応（ﾘｰﾄﾞﾀｲﾑをｷｰ項目に追加） by 高木
'************************************************************************
	Dim xSql
	Dim xIdx
	Dim xTable
	Dim xField
	Dim xCnt
	Dim xMessage
	Dim xScopeId_1
	Dim xScopeId_2
	Dim xagstrTblData()
	Dim xCnt2
	Dim xTempCnt
	Dim xTempTbl()
	'キー項目
	Dim xSessionID				'SESSIONID
	Dim xSakuseiNichiji			'作成日時
	Dim xButsuryuShiiresakiCd	'物流ｾﾝﾀｰ仕入先CD
	Dim xButsuryuCd				'物流ｾﾝﾀｰCD
	Dim xKigyoCd				'企業CD
	Dim xShiiresakiCd			'仕入先CD
	Dim xKoguchiCd				'小口仕入先CD
	Dim xTaisyo					'対象年月日
	Dim xNyuryokuKubun			'入力区分
	Dim xNyusyukkoKubun			'入出庫区分
	Dim xKigyosyokuzaiCd		'企業食材CD

	'キー項目初期化
	xSessionID = 0
	xSakuseiNichiji = 0
	xButsuryuShiiresakiCd = 0
	xButsuryuCd = 0
	xKigyoCd = 0
	xShiiresakiCd = 0
	xKoguchiCd = 0
	xTaisyo = 0
	xNyuryokuKubun = 0
	xNyusyukkoKubun = 0
	xKigyosyokuzaiCd = 0

'ｴﾗｰ時も次のｽﾃｯﾌﾟへ進む
On Error Resume Next
	
	afUpdate = False
		
	xSql = ""
	xSql = xSql & "SELECT WG_物流ｾﾝﾀｰ在庫入力.SESSIONID"
	xSql = xSql & "     , WG_物流ｾﾝﾀｰ在庫入力.作成日時"
	xSql = xSql & "     , WG_物流ｾﾝﾀｰ在庫入力.ID"
	xSql = xSql & "     , WG_物流ｾﾝﾀｰ在庫入力.物流ｾﾝﾀｰ仕入先CD"
	xSql = xSql & "     , WG_物流ｾﾝﾀｰ在庫入力.物流ｾﾝﾀｰCD"
	xSql = xSql & "     , WG_物流ｾﾝﾀｰ在庫入力.企業CD"
	xSql = xSql & "     , WG_物流ｾﾝﾀｰ在庫入力.仕入先CD"
	xSql = xSql & "     , ISNULL(WG_物流ｾﾝﾀｰ在庫入力.小口仕入先CD,0) AS 小口仕入先CD"
	xSql = xSql & "     , WG_物流ｾﾝﾀｰ在庫入力.仕入先名称"
	xSql = xSql & "     , WG_物流ｾﾝﾀｰ在庫入力.対象年月日"
	xSql = xSql & "     , WG_物流ｾﾝﾀｰ在庫入力.入力区分"
	xSql = xSql & "     , WG_物流ｾﾝﾀｰ在庫入力.入出庫区分"
	xSql = xSql & "     , WG_物流ｾﾝﾀｰ在庫入力.企業食材CD"
	xSql = xSql & "     , WG_物流ｾﾝﾀｰ在庫入力.企業食材名称"
	xSql = xSql & "     , WG_物流ｾﾝﾀｰ在庫入力.規格"
	xSql = xSql & "     , WG_物流ｾﾝﾀｰ在庫入力.単価単位"
	xSql = xSql & "     , WG_物流ｾﾝﾀｰ在庫入力.理論在庫"
	xSql = xSql & "     , WG_物流ｾﾝﾀｰ在庫入力.数量"
	xSql = xSql & "     , WG_物流ｾﾝﾀｰ在庫入力.移動元ID"
	xSql = xSql & "     , WG_物流ｾﾝﾀｰ在庫入力.移動先ID"
	xSql = xSql & "     , WG_物流ｾﾝﾀｰ在庫入力.移動先物流ｾﾝﾀｰCD"
	xSql = xSql & "     , WG_物流ｾﾝﾀｰ在庫入力.移動先物流ｾﾝﾀｰ名"
	xSql = xSql & "     , WG_物流ｾﾝﾀｰ在庫入力.旧移動数量"
	xSql = xSql & "     , WG_物流ｾﾝﾀｰ在庫入力.新移動数量"
	xSql = xSql & "     , WG_物流ｾﾝﾀｰ在庫入力.ﾘｰﾄﾞﾀｲﾑ"
	xSql = xSql & "     , WG_物流ｾﾝﾀｰ在庫入力.ﾒﾓ"
	xSql = xSql & "     , WG_物流ｾﾝﾀｰ在庫入力_2.新移動数量合計"
	xSql = xSql & "     , WG_物流ｾﾝﾀｰ在庫入力_2.差引数量合計"
	xSql = xSql & "     , WG_物流ｾﾝﾀｰ在庫入力.新ﾘｰﾄﾞﾀｲﾑ"
	xSql = xSql & "  FROM WG_物流ｾﾝﾀｰ在庫入力 "
	xSql = xSql & "     , (SELECT SESSIONID"
	xSql = xSql & "             , 作成日時"
	xSql = xSql & "             , 物流ｾﾝﾀｰ仕入先CD"
	xSql = xSql & "             , 物流ｾﾝﾀｰCD"
	xSql = xSql & "             , 企業CD"
	xSql = xSql & "             , 仕入先CD"
	xSql = xSql & "             , ISNULL(小口仕入先CD,0) AS 小口仕入先CD"
	xSql = xSql & "             , 対象年月日"
	xSql = xSql & "             , 入力区分"
	xSql = xSql & "             , 入出庫区分,企業食材CD"
	xSql = xSql & "             , SUM(ISNULL(新移動数量,0)) AS 新移動数量合計"
	xSql = xSql & "             , SUM(ISNULL(旧移動数量,0)-ISNULL(新移動数量,0)) AS 差引数量合計 "
	xSql = xSql & "          FROM WG_物流ｾﾝﾀｰ在庫入力"
	xSql = xSql & "		    GROUP BY"
	xSql = xSql & "               SESSIONID"
	xSql = xSql & "             , 作成日時"
	xSql = xSql & "             , 物流ｾﾝﾀｰ仕入先CD"
	xSql = xSql & "             , 物流ｾﾝﾀｰCD,企業CD"
	xSql = xSql & "             , 仕入先CD"
	xSql = xSql & "             , 小口仕入先CD"
	xSql = xSql & "             , 対象年月日"
	xSql = xSql & "             , 入力区分"
	xSql = xSql & "             , 入出庫区分"
	xSql = xSql & "             , 企業食材CD"
	xSql = xSql & "       ) WG_物流ｾﾝﾀｰ在庫入力_2 "
	xSql = xSql & " WHERE WG_物流ｾﾝﾀｰ在庫入力.SESSIONID = WG_物流ｾﾝﾀｰ在庫入力_2.SESSIONID"
	xSql = xSql & "   AND WG_物流ｾﾝﾀｰ在庫入力.作成日時 = WG_物流ｾﾝﾀｰ在庫入力_2.作成日時"
	xSql = xSql & "   AND WG_物流ｾﾝﾀｰ在庫入力.物流ｾﾝﾀｰ仕入先CD = WG_物流ｾﾝﾀｰ在庫入力_2.物流ｾﾝﾀｰ仕入先CD"
	xSql = xSql & "   AND WG_物流ｾﾝﾀｰ在庫入力.物流ｾﾝﾀｰCD = WG_物流ｾﾝﾀｰ在庫入力_2.物流ｾﾝﾀｰCD"
	xSql = xSql & "   AND WG_物流ｾﾝﾀｰ在庫入力.企業CD = WG_物流ｾﾝﾀｰ在庫入力_2.企業CD"
	xSql = xSql & "   AND WG_物流ｾﾝﾀｰ在庫入力.仕入先CD = WG_物流ｾﾝﾀｰ在庫入力_2.仕入先CD"
	xSql = xSql & "   AND ISNULL(WG_物流ｾﾝﾀｰ在庫入力.小口仕入先CD, 0) = WG_物流ｾﾝﾀｰ在庫入力_2.小口仕入先CD"
	xSql = xSql & "   AND WG_物流ｾﾝﾀｰ在庫入力.対象年月日 = WG_物流ｾﾝﾀｰ在庫入力_2.対象年月日"
	xSql = xSql & "   AND WG_物流ｾﾝﾀｰ在庫入力.入力区分 = WG_物流ｾﾝﾀｰ在庫入力_2.入力区分"
	xSql = xSql & "   AND WG_物流ｾﾝﾀｰ在庫入力.入出庫区分 = WG_物流ｾﾝﾀｰ在庫入力_2.入出庫区分"
	xSql = xSql & "   AND WG_物流ｾﾝﾀｰ在庫入力.企業食材CD = WG_物流ｾﾝﾀｰ在庫入力_2.企業食材CD"
	xSql = xSql & "   AND WG_物流ｾﾝﾀｰ在庫入力.SESSIONID ='" & agstrSessionID & "'"
	xSql = xSql & "   AND WG_物流ｾﾝﾀｰ在庫入力.作成日時 ='" & apstrSysDate & "'"
	xSql = xSql & " ORDER BY"
	xSql = xSql & "       ID"
	'SQL実行
	Select Case cfMkArraySearchData(xSql, xCnt, agstrWKTblData, False)
		Case SQL_NG
			Call csOutputLogTxt(err.number, "afUpdate(meisai.asp):" & err.Description & "【SQL】:" & xSql, "Error", "ggf370")
			apintError = SQL_NG
			Exit Function
		Case SQL_DATA_NONE,SQL_DATA_DEL
			apintError = SQL_DATA_NONE
			Exit Function
	End Select

	'排他チェック
	xSql = ""
	xSql = xSql & "SELECT COUNT(更新日付) "
	xSql = xSql & "  FROM G_物流ｾﾝﾀｰ在庫入力F "
	xSql = xSql & " INNER JOIN"
	xSql = xSql & "       WG_物流ｾﾝﾀｰ在庫入力"
	xSql = xSql & "    ON WG_物流ｾﾝﾀｰ在庫入力.物流ｾﾝﾀｰ仕入先CD = G_物流ｾﾝﾀｰ在庫入力F.物流ｾﾝﾀｰ仕入先CD"
	xSql = xSql & "   AND WG_物流ｾﾝﾀｰ在庫入力.物流ｾﾝﾀｰCD = G_物流ｾﾝﾀｰ在庫入力F.物流ｾﾝﾀｰCD"
	xSql = xSql & "   AND WG_物流ｾﾝﾀｰ在庫入力.企業CD = G_物流ｾﾝﾀｰ在庫入力F.企業CD"
	'xSql = xSql & "   AND WG_物流ｾﾝﾀｰ在庫入力.仕入先CD = G_物流ｾﾝﾀｰ在庫入力F.仕入先CD"
	'xSql = xSql & "   AND WG_物流ｾﾝﾀｰ在庫入力.小口仕入先CD = G_物流ｾﾝﾀｰ在庫入力F.小口仕入先CD"
	xSql = xSql & "   AND WG_物流ｾﾝﾀｰ在庫入力.対象年月日 = G_物流ｾﾝﾀｰ在庫入力F.対象年月日"
	xSql = xSql & "   AND WG_物流ｾﾝﾀｰ在庫入力.入力区分 = G_物流ｾﾝﾀｰ在庫入力F.入力区分"
	xSql = xSql & "   AND WG_物流ｾﾝﾀｰ在庫入力.入出庫区分 = G_物流ｾﾝﾀｰ在庫入力F.入出庫区分"
	xSql = xSql & "   AND WG_物流ｾﾝﾀｰ在庫入力.企業食材CD = G_物流ｾﾝﾀｰ在庫入力F.企業食材CD"
	xSql = xSql & " WHERE WG_物流ｾﾝﾀｰ在庫入力.SESSIONID ='" & agstrSessionID & "'"
	xSql = xSql & "   AND WG_物流ｾﾝﾀｰ在庫入力.作成日時 = '" & apstrSysDate & "'"
	xSql = xSql & "   AND G_物流ｾﾝﾀｰ在庫入力F.更新日付 > '" & apstrSysDate & "'"
	'SQL実行
	Select Case cfMkArraySearchData(xSql, xCnt2, xagstrTblData, False)
		Case SQL_DATA_NONE,SQL_DATA_DEL
		Case SQL_NG
			Call csOutputLogTxt(err.number, "afUpdate(meisai.asp):" & err.Description & "【SQL】:" & xSql, "Error", "ggf370")
			apintError = SQL_NG
			Exit Function
	End Select
	
	'対象データが存在すればエラーとする
	If CInt(xagstrTblData(0,0)) > 0 Then
		apintError = 4
		Exit Function
	End If
	
	objconn.BeginTrans

	'WK件数分ループ処理
	For xIdx = 0 To xCnt-1

		If agintNyuryoku <> 4 Then
			'★★★★★ 移動以外の場合の処理 ★★★★★
			
			If CLng(agstrWKTblData(18,xIdx)) = 0 And Not isnull(agstrWKTblData(17,xIdx)) Then
				'移動元ID=0かつ入力された数量がNotNullの場合はINSERT
				xMessage = "afUpdate(INSERT):"
				
				xSql = ""
				xSql = xSql & "INSERT INTO G_物流ｾﾝﾀｰ在庫入力F" 
				xSql = xSql & "     ( 物流ｾﾝﾀｰ仕入先CD" 
				xSql = xSql & "     , 物流ｾﾝﾀｰCD" 
				xSql = xSql & "     , 企業CD"
				xSql = xSql & "     , 仕入先CD" 
				xSql = xSql & "     , 小口仕入先CD" 
				xSql = xSql & "     , 企業食材CD"
				xSql = xSql & "     , 対象年月" 
				xSql = xSql & "     , 対象年月日" 
				xSql = xSql & "     , 入力区分"
				xSql = xSql & "     , 入出庫区分" 
				xSql = xSql & "     , 数量" 
				xSql = xSql & "     , ﾘｰﾄﾞﾀｲﾑ" 
				xSql = xSql & "     , ﾒﾓ" 
				xSql = xSql & "     , ﾕｰｻﾞID" 
				xSql = xSql & "     , 更新日付"
				xSql = xSql & ") VALUES ("
				xSql = xSql & "      " & agstrWKTblData(3, xIdx)
				xSql = xSql & "     , " & agstrWKTblData(4, xIdx)
				xSql = xSql & "     , " & agstrWKTblData(5, xIdx)
				xSql = xSql & "     , 0"
				xSql = xSql & "     , 0"
				'xSql = xSql & "     , " & agstrWKTblData(6, xIdx)
				'xSql = xSql & "     , ISNULL(" & agstrWKTblData(7, xIdx) & ",0)"
				xSql = xSql & "     , '" & agstrWKTblData(12, xIdx) & "'"
				xSql = xSql & "     , '" & Left(agstrWKTblData(9, xIdx),7) & "'"
				xSql = xSql & "     , '" & agstrWKTblData(9, xIdx) & "'"
				xSql = xSql & "     , " & agstrWKTblData(10, xIdx)
				xSql = xSql & "     , " & agstrWKTblData(11, xIdx)
				xSql = xSql & "     , " & agstrWKTblData(17, xIdx)
				xSql = xSql & "     , 0"
				xSql = xSql & "     , '" & agstrWKTblData(25, xIdx) & "'"
				xSql = xSql & "     , '" & Trim(CStr(Session("LogonID"))) & "'"
				xSql = xSql & "     , '" & apstrOutputDate & "'"
				xSql = xSql & ")"
				'SQL実行
				objconn.execute xSql
				If err<>0 Then
					objConn.RollbackTrans
					Call csOutputLogTxt(err.number, xMessage & err.Description, "Error","ggf370")
					apintError = 3
					Exit Function
				End If
				
			ElseIf CLng(agstrWKTblData(18,xIdx)) <> 0 And Not isnull(agstrWKTblData(17,xIdx)) Then
				'移動元ID<>0かつ入力された数量がNotNullの場合はUPDATE
				xMessage = "afUpdate(UPDATE):"
				
				xSql = ""
				xSql = xSql & "UPDATE G_物流ｾﾝﾀｰ在庫入力F"
				xSql = xSql & "   SET 数量 =" & agstrWKTblData(17, xIdx)
				xSql = xSql & "     , ﾒﾓ = '" & agstrWKTblData(25, xIdx) & "'"
				xSql = xSql & "     , ﾕｰｻﾞID = '" & Trim(CStr(Session("LogonID"))) & "'"
				xSql = xSql & "     , 更新日付 = '" & apstrOutputDate & "'"
				xSql = xSql & " WHERE ID = " & clng(agstrWKTblData(18,xIdx))
				'SQL実行
				objconn.execute xSql
				If err<>0 Then
					objConn.RollbackTrans
					Call csOutputLogTxt(err.number, xMessage & err.Description, "Error","ggf370")
					apintError = 3
					Exit Function
				End If
				
			End If
			
		Else
			'★★★★★ 移動の場合の処理 ★★★★★
			
			If CLng(agstrWKTblData(18,xIdx)) = 0 And (agstrWKTblData(23,xIdx)<>"" Or Not isnull(agstrWKTblData(23,xIdx))) Then
				'新規データか既存データを移動元IDで判断する
				'移動元IDが0ならば新規データ
				'移動元ID=0かつ入力された数量（新移動数量）がNotNullの場合はINSERT
				If agstrWKTblData(0,xIdx) <> xSessionID Or _
						agstrWKTblData(1,xIdx) <> xSakuseiNichiji Or _
						CLng(agstrWKTblData(3,xIdx)) <> CLng(xButsuryuShiiresakiCd) Or _
						CLng(agstrWKTblData(4,xIdx)) <> CLng(xButsuryuCd) Or _
						CLng(agstrWKTblData(5,xIdx)) <> CLng(xKigyoCd) Or _
						CLng(agstrWKTblData(6,xIdx)) <> CLng(xShiiresakiCd) Or _
						CLng(agstrWKTblData(7,xIdx)) <> CLng(xKoguchiCd) Or _
						agstrWKTblData(9,xIdx) <> xTaisyo Or _
						CLng(agstrWKTblData(10,xIdx)) <> CLng(xNyuryokuKubun) Or _
						CLng(agstrWKTblData(11,xIdx)) <> CLng(xNyusyukkoKubun) Or _
						agstrWKTblData(12,xIdx) <> xKigyosyokuzaiCd Or _
						xIdx = 0 Then
					'キーブレイク処理
									   				   
					'スコープインデックスクリア
					xScopeId_1 = ""
					xScopeId_2 = ""
				   
					xMessage = "afUpdate(INSERT):"
					
					'①移動元
					xSql = ""
					xSql = xSql & "INSERT INTO G_物流ｾﾝﾀｰ在庫入力F" 
					xSql = xSql & "     ( 物流ｾﾝﾀｰ仕入先CD" 
					xSql = xSql & "     , 物流ｾﾝﾀｰCD" 
					xSql = xSql & "     , 企業CD"
					xSql = xSql & "     , 仕入先CD" 
					xSql = xSql & "     , 小口仕入先CD" 
					xSql = xSql & "     , 企業食材CD"
					xSql = xSql & "     , 対象年月" 
					xSql = xSql & "     , 対象年月日" 
					xSql = xSql & "     , 入力区分"
					xSql = xSql & "     , 入出庫区分" 
					xSql = xSql & "     , 数量" 
					xSql = xSql & "     , ﾘｰﾄﾞﾀｲﾑ" 
					xSql = xSql & "     , ﾒﾓ" 
					xSql = xSql & "     , ﾕｰｻﾞID" 
					xSql = xSql & "     , 更新日付"
					xSql = xSql & "     ) "
					xSql = xSql & "SELECT WG_物流ｾﾝﾀｰ在庫入力.物流ｾﾝﾀｰ仕入先CD" 
					xSql = xSql & "     , WG_物流ｾﾝﾀｰ在庫入力.物流ｾﾝﾀｰCD" 
					xSql = xSql & "     , WG_物流ｾﾝﾀｰ在庫入力.企業CD"
					xSql = xSql & "     , 0"
					xSql = xSql & "     , 0"
					'xSql = xSql & "     , WG_物流ｾﾝﾀｰ在庫入力.仕入先CD" 
					'xSql = xSql & "     , ISNULL(WG_物流ｾﾝﾀｰ在庫入力.小口仕入先CD,0)" 
					xSql = xSql & "     , WG_物流ｾﾝﾀｰ在庫入力.企業食材CD" 
					xSql = xSql & "     , LEFT(WG_物流ｾﾝﾀｰ在庫入力.対象年月日,7)" 
					xSql = xSql & "     , WG_物流ｾﾝﾀｰ在庫入力.対象年月日" 
					xSql = xSql & "     , WG_物流ｾﾝﾀｰ在庫入力.入力区分" 
					xSql = xSql & "     , WG_物流ｾﾝﾀｰ在庫入力.入出庫区分" 
					If isnull(agstrWKTblData(17,xIdx)) Then
						xSql = xSql & "     , " & agstrWKTblData(26,xIdx)
					Else
						xSql = xSql & "     , " & agstrWKTblData(17,xIdx) - agstrWKTblData(27,xIdx)
					End If
					xSql = xSql & "     , 0 AS ﾘｰﾄﾞﾀｲﾑ" 
					xSql = xSql & "     , NULL AS ﾒﾓ" 
					xSql = xSql & "     , '" & Trim(CStr(Session("LogonID"))) & "'"
					xSql = xSql & "     , '" & apstrOutputDate & "'"
					xSql = xSql & "  FROM WG_物流ｾﾝﾀｰ在庫入力" 
					xSql = xSql & " WHERE SESSIONID = '" & agstrWKTblData(0, xIdx) & "'"
					xSql = xSql & "   AND 作成日時 = '" & agstrWKTblData(1, xIdx) & "'"
					xSql = xSql & "   AND ID = " & agstrWKTblData(2, xIdx)
					'SQL実行
					objconn.execute xSql
					If err<>0 Then
						objConn.RollbackTrans
						Call csOutputLogTxt(err.number, xMessage & err.Description, "Error","ggf370")
						apintError = 3
						Exit Function
					End If
					
					'最新のIDを変数に格納
					xSql = ""
					xSql = xSql & ";SELECT SCOPE_IDENTITY() AS SCOPE" 
					Select Case cfGetSearchData(xSql, xScopeId_1, False)
						Case SQL_NG
							objConn.RollbackTrans
							call csOutputLogTxt(err.number, "afUpdate(meisai.asp):" & err.Description & "【SQL】:" & xSql, "Error", "ggf370")
							apintError = SQL_NG
							Exit Function
						Case SQL_DATA_NONE,SQL_DATA_DEL
							objConn.RollbackTrans
							apintError = SQL_DATA_NONE
							Exit Function
					End Select
				
				End If
				
				'②移動先
				xSql = ""
				xSql = xSql & "INSERT INTO G_物流ｾﾝﾀｰ在庫入力F" 
				xSql = xSql & "     ( 物流ｾﾝﾀｰ仕入先CD" 
				xSql = xSql & "     , 物流ｾﾝﾀｰCD" 
				xSql = xSql & "     , 企業CD"
				xSql = xSql & "     , 仕入先CD" 
				xSql = xSql & "     , 小口仕入先CD" 
				xSql = xSql & "     , 企業食材CD"
				xSql = xSql & "     , 対象年月" 
				xSql = xSql & "     , 対象年月日" 
				xSql = xSql & "     , 入力区分"
				xSql = xSql & "     , 入出庫区分" 
				xSql = xSql & "     , 数量" 
				xSql = xSql & "     , ﾘｰﾄﾞﾀｲﾑ" 
				xSql = xSql & "     , ﾒﾓ" 
				xSql = xSql & "     , ﾕｰｻﾞID" 
				xSql = xSql & "     , 更新日付"
				xSql = xSql & "     ) "
				xSql = xSql & "SELECT WG_物流ｾﾝﾀｰ在庫入力.物流ｾﾝﾀｰ仕入先CD" 
				xSql = xSql & "     , WG_物流ｾﾝﾀｰ在庫入力.移動先物流ｾﾝﾀｰCD" 
				xSql = xSql & "     , WG_物流ｾﾝﾀｰ在庫入力.企業CD"
				xSql = xSql & "     , 0"
				xSql = xSql & "     , 0"
				'xSql = xSql & "     , WG_物流ｾﾝﾀｰ在庫入力.仕入先CD" 
				'xSql = xSql & "     , ISNULL(WG_物流ｾﾝﾀｰ在庫入力.小口仕入先CD,0)" 
				xSql = xSql & "     , WG_物流ｾﾝﾀｰ在庫入力.企業食材CD" 
				xSql = xSql & "     , LEFT(CONVERT(varchar,DATEADD(DAY,WG_物流ｾﾝﾀｰ在庫入力.新ﾘｰﾄﾞﾀｲﾑ,WG_物流ｾﾝﾀｰ在庫入力.対象年月日),111),7)" 
				xSql = xSql & "     , CONVERT(varchar,DATEADD(DAY,WG_物流ｾﾝﾀｰ在庫入力.新ﾘｰﾄﾞﾀｲﾑ,WG_物流ｾﾝﾀｰ在庫入力.対象年月日),111) " 
				xSql = xSql & "     , WG_物流ｾﾝﾀｰ在庫入力.入力区分" 
				xSql = xSql & "     , 2" 
				xSql = xSql & "     , WG_物流ｾﾝﾀｰ在庫入力.新移動数量" 
				xSql = xSql & "     , WG_物流ｾﾝﾀｰ在庫入力.新ﾘｰﾄﾞﾀｲﾑ" 
				xSql = xSql & "     , WG_物流ｾﾝﾀｰ在庫入力.ﾒﾓ" 
				xSql = xSql & "     , '" & Trim(CStr(Session("LogonID"))) & "'"
				xSql = xSql & "     , '" & apstrOutputDate & "'"
				xSql = xSql & "  FROM WG_物流ｾﾝﾀｰ在庫入力 " 
				xSql = xSql & " WHERE SESSIONID = '" & agstrWKTblData(0, xIdx) & "'"
				xSql = xSql & "   AND 作成日時 = '" & agstrWKTblData(1, xIdx) & "'"
				xSql = xSql & "   AND ID = " & agstrWKTblData(2, xIdx)
				'SQL実行
				objconn.execute xSql
				If err <> 0 Then
					objConn.RollbackTrans
					Call csOutputLogTxt(err.number, xMessage & err.Description, "Error","ggf370")
					apintError = 3
					Exit Function
				End If
				
				'最新のIDを変数に格納
				xSql = ""
				xSql = xSql & ";SELECT SCOPE_IDENTITY() AS SCOPE "
				Select Case cfGetSearchData(xSql,xScopeId_2,false)
					Case SQL_NG
						objConn.RollbackTrans
						call csOutputLogTxt(err.number, "afUpdate(meisai.asp):" & err.Description & "【SQL】:" & xSql, "Error", "ggf370")
						apintError = SQL_NG
						Exit Function
					Case SQL_DATA_NONE,SQL_DATA_DEL
						objConn.RollbackTrans
						apintError = SQL_DATA_NONE
						Exit Function
				End Select

				'③移動入力
				'移動元のIDと移動先のIDでデータを作成
				xSql = ""
				xSql = xSql & "INSERT INTO G_物流ｾﾝﾀｰ移動入力F" 
				xSql = xSql & "     ( 移動元ID" 
				xSql = xSql & "     , 移動先ID" 
				xSql = xSql & "     , ﾕｰｻﾞID" 
				xSql = xSql & "     , 更新日付"
				xSql = xSql & ") VALUES ("
				xSql = xSql & xScopeId_1
				xSql = xSql & "     , " & xScopeId_2
				xSql = xSql & "     , '" & Trim(CStr(Session("LogonID"))) & "'"
				xSql = xSql & "     , '" & apstrOutputDate & "'"
				xSql = xSql & ")"
				'SQL実行
				objconn.execute xSql
				If err <> 0 Then
					objConn.RollbackTrans
					Call csOutputLogTxt(err.number, xMessage & err.Description, "Error","ggf370")
					apintError = 3
					Exit Function
				End If
				
				'キー項目入れ換え
				xSessionID            = agstrWKTblData(0,xIdx)
				xSakuseiNichiji       = agstrWKTblData(1,xIdx)
				xButsuryuShiiresakiCd = agstrWKTblData(3,xIdx)
				xButsuryuCd           = agstrWKTblData(4,xIdx)
				xKigyoCd              = agstrWKTblData(5,xIdx)
				xShiiresakiCd         = agstrWKTblData(6,xIdx)
				xKoguchiCd            = agstrWKTblData(7,xIdx)
				xTaisyo               = agstrWKTblData(9,xIdx)
				xNyuryokuKubun        = agstrWKTblData(10,xIdx)
				xNyusyukkoKubun       = agstrWKTblData(11,xIdx)
				xKigyosyokuzaiCd      = agstrWKTblData(12,xIdx)

			ElseIf CLng(agstrWKTblData(18,xIdx)) <> 0 And (agstrWKTblData(23,xIdx)<>"" Or Not isnull(agstrWKTblData(23,xIdx))) Then
				'既存データ処理
				If agstrWKTblData(0,xIdx) <> xSessionID Or _
						agstrWKTblData(1,xIdx) <> xSakuseiNichiji Or _
						CLng(agstrWKTblData(3,xIdx)) <> CLng(xButsuryuShiiresakiCd) Or _
						CLng(agstrWKTblData(4,xIdx)) <> CLng(xButsuryuCd) Or _
						CLng(agstrWKTblData(5,xIdx)) <> CLng(xKigyoCd) Or _
						CLng(agstrWKTblData(6,xIdx)) <> CLng(xShiiresakiCd) Or _
						CLng(agstrWKTblData(7,xIdx)) <> CLng(xKoguchiCd) Or _
						agstrWKTblData(9,xIdx) <> xTaisyo Or _
						CLng(agstrWKTblData(10,xIdx)) <> CLng(xNyuryokuKubun) Or _
						CLng(agstrWKTblData(11,xIdx)) <> CLng(xNyusyukkoKubun) Or _
						agstrWKTblData(12,xIdx) <> xKigyosyokuzaiCd Then
					'キーブレイク処理
										   				   
					'スコープインデックスクリア
					xScopeId_1 = ""
					xScopeId_2 = ""
				   
					xMessage = "afUpdate(UPDATE):"
					'①移動元
					xSql = "UPDATE G_物流ｾﾝﾀｰ在庫入力F" 
					If isnull(agstrWKTblData(17,xIdx)) then
						xSql = xSql & "   SET 数量 = " & agstrWKTblData(26,xIdx)
					Else
						xSql = xSql & "   SET 数量 = " & agstrWKTblData(17,xIdx) - agstrWKTblData(27,xIdx)
					End If
					xSql = xSql & "     , ﾕｰｻﾞID = '" & Trim(CStr(Session("LogonID"))) & "'"
					xSql = xSql & "     , 更新日付 = '" & apstrOutputDate & "'"
					xSql = xSql & " WHERE ID = " & clng(agstrWKTblData(18,xIdx))
					'SQL実行
					objconn.execute xSql
					If err <> 0 Then
						objConn.RollbackTrans
						Call csOutputLogTxt(err.number, xMessage & err.Description, "Error","ggf370")
						apintError = 3
						Exit Function
					End If
				
					'対象のIDを変数に保持
					xScopeId_1 = agstrWKTblData(18, xIdx)
				End If
				
				If CLng(agstrWKTblData(19, xIdx)) = 0 Then
					'移動先が0（＝新規）
					'②移動先
					xSql = ""
					xSql = xSql & "INSERT INTO G_物流ｾﾝﾀｰ在庫入力F" 
					xSql = xSql & "     ( 物流ｾﾝﾀｰ仕入先CD"
					xSql = xSql & "     , 物流ｾﾝﾀｰCD" 
					xSql = xSql & "     , 企業CD"
					xSql = xSql & "     , 仕入先CD" 
					xSql = xSql & "     , 小口仕入先CD" 
					xSql = xSql & "     , 企業食材CD"
					xSql = xSql & "     , 対象年月" 
					xSql = xSql & "     , 対象年月日" 
					xSql = xSql & "     , 入力区分"
					xSql = xSql & "     , 入出庫区分" 
					xSql = xSql & "     , 数量" 
					xSql = xSql & "     , ﾘｰﾄﾞﾀｲﾑ" 
					xSql = xSql & "     , ﾒﾓ" 
					xSql = xSql & "     , ﾕｰｻﾞID" 
					xSql = xSql & "     , 更新日付"
					xSql = xSql & "     ) "
					xSql = xSql & "SELECT WG_物流ｾﾝﾀｰ在庫入力.物流ｾﾝﾀｰ仕入先CD" 
					xSql = xSql & "     , WG_物流ｾﾝﾀｰ在庫入力.移動先物流ｾﾝﾀｰCD" 
					xSql = xSql & "     , WG_物流ｾﾝﾀｰ在庫入力.企業CD"
					xSql = xSql & "     , 0"
					xSql = xSql & "     , 0"
					'xSql = xSql & "     , WG_物流ｾﾝﾀｰ在庫入力.仕入先CD" 
					'xSql = xSql & "     , ISNULL(WG_物流ｾﾝﾀｰ在庫入力.小口仕入先CD,0)" 
					xSql = xSql & "     , WG_物流ｾﾝﾀｰ在庫入力.企業食材CD" 
					xSql = xSql & "     , LEFT(CONVERT(varchar,DATEADD(DAY,WG_物流ｾﾝﾀｰ在庫入力.新ﾘｰﾄﾞﾀｲﾑ,WG_物流ｾﾝﾀｰ在庫入力.対象年月日),111),7)" 
					xSql = xSql & "     , CONVERT(varchar,DATEADD(DAY,WG_物流ｾﾝﾀｰ在庫入力.新ﾘｰﾄﾞﾀｲﾑ,WG_物流ｾﾝﾀｰ在庫入力.対象年月日),111) " 
					xSql = xSql & "     , WG_物流ｾﾝﾀｰ在庫入力.入力区分" 
					xSql = xSql & "     , 2" 
					xSql = xSql & "     , WG_物流ｾﾝﾀｰ在庫入力.新移動数量" 
					xSql = xSql & "     , WG_物流ｾﾝﾀｰ在庫入力.新ﾘｰﾄﾞﾀｲﾑ" 
					xSql = xSql & "     , WG_物流ｾﾝﾀｰ在庫入力.ﾒﾓ" 
					xSql = xSql & "     , '" & Trim(CStr(Session("LogonID"))) & "'"
					xSql = xSql & "     , '" & apstrOutputDate & "'"
					xSql = xSql & "  FROM WG_物流ｾﾝﾀｰ在庫入力 " 
					xSql = xSql & " WHERE SESSIONID = '" & agstrWKTblData(0, xIdx) & "'"
					xSql = xSql & "   AND 作成日時 = '" & agstrWKTblData(1, xIdx) & "'"
					xSql = xSql & "   AND ID = " & agstrWKTblData(2, xIdx)
					'SQL実行
					objconn.execute xSql
					If err <> 0 Then
						objConn.RollbackTrans
						Call csOutputLogTxt(err.number, xMessage & err.Description, "Error","ggf370")
						apintError = 3
						Exit Function
					End If
					
					'最新のIDを変数に格納
					xSql = ""
					xSql = xSql & ";SELECT SCOPE_IDENTITY() AS SCOPE " 
					Select Case cfGetSearchData(xSql, xScopeId_2, False)
						Case SQL_NG
							objConn.RollbackTrans
							call csOutputLogTxt(err.number, "afUpdate(meisai.asp):" & err.Description & "【SQL】:" & xSql, "Error", "ggf370")
							apintError = SQL_NG
							Exit Function
						Case SQL_DATA_NONE,SQL_DATA_DEL
							objConn.RollbackTrans
							apintError = SQL_DATA_NONE
							Exit Function
					End Select

					'移動先が0（＝新規）の場合は移動入力データを作成する
					'③移動入力
					'移動元のIDと移動先のIDでデータを作成
					xSql = ""
					xSql = xSql & "INSERT INTO G_物流ｾﾝﾀｰ移動入力F" 
					xSql = xSql & "     ( 移動元ID" 
					xSql = xSql & "     , 移動先ID" 
					xSql = xSql & "     , ﾕｰｻﾞID" 
					xSql = xSql & "     , 更新日付"
					xSql = xSql & ") VALUES ("
					xSql = xSql & xScopeId_1
					xSql = xSql & "     , " & xScopeId_2
					xSql = xSql & "     , '" & Trim(CStr(Session("LogonID"))) & "'"
					xSql = xSql & "     , '" & apstrOutputDate & "'"
					xSql = xSql & ")"
					'SQL実行
					objconn.execute xSql
					If err <> 0 Then
						objConn.RollbackTrans
						Call csOutputLogTxt(err.number, xMessage & err.Description, "Error","ggf370")
						apintError = 3
						Exit Function
					End If
					
				Else
					'移動先が0以外（＝更新）
					if cint(agstrWKTblData(24, xIdx)) = cint(agstrWKTblData(28, xIdx)) then
						'ﾘｰﾄﾞﾀｲﾑ変更なし
						xMessage = "afUpdate(UPDATE):"
						'②移動先
						xSql = ""
						xSql = xSql & "UPDATE G_物流ｾﾝﾀｰ在庫入力F" 
						xSql = xSql & "   SET 対象年月日 = CONVERT(varchar,'" & DATEADD("d",agstrWKTblData(24, xIdx),agstrWKTblData(9, xIdx)) & "',111)"
						xSql = xSql & "     , 数量       = " & agstrWKTblData(23, xIdx)
						xSql = xSql & "     , ﾘｰﾄﾞﾀｲﾑ    = " & agstrWKTblData(24, xIdx)
						xSql = xSql & "     , ﾒﾓ         = '" & agstrWKTblData(25, xIdx) & "'"
						xSql = xSql & "     , ﾕｰｻﾞID     = '" & Trim(CStr(Session("LogonID"))) & "'"
						xSql = xSql & "     , 更新日付   = '" & apstrOutputDate & "'"
						xSql = xSql & " WHERE ID         = " & clng(agstrWKTblData(19,xIdx))
						'SQL実行
						objconn.execute xSql
						If err <> 0 Then
							objConn.RollbackTrans
							Call csOutputLogTxt(err.number, xMessage & err.Description, "Error","ggf370")
							apintError = 3
							Exit Function
						End If
					else
						'ﾘｰﾄﾞﾀｲﾑ変更あり
						xMessage = "afUpdate(INSERT):"
						'②旧移動先の数量を0に更新
						xSql = ""
						xSql = xSql & "UPDATE G_物流ｾﾝﾀｰ在庫入力F" 
						xSql = xSql & "   SET 数量 = 0"
						xSql = xSql & "     , ﾒﾓ   = NULL"
						xSql = xSql & "     , ﾕｰｻﾞID = '" & Trim(CStr(Session("LogonID"))) & "'"
						xSql = xSql & "     , 更新日付 = '" & apstrOutputDate & "'"
						xSql = xSql & " WHERE ID = " & clng(agstrWKTblData(19,xIdx))
						'SQL実行
						objconn.execute xSql
						If err <> 0 Then
							objConn.RollbackTrans
							Call csOutputLogTxt(err.number, xMessage & err.Description, "Error", "ggf370")
							apintError = 3
							Exit Function
						End if
						
						'③新移動先データを作成
						'既存データの存在チェック
						xSql = ""
						xSql = xSql & "SELECT G_物流ｾﾝﾀｰ在庫入力F.ID"
						xSql = xSql & "  FROM G_物流ｾﾝﾀｰ在庫入力F"
						xSql = xSql & " INNER JOIN"
						xSql = xSql & "       WG_物流ｾﾝﾀｰ在庫入力"
						xSql = xSql & "    ON G_物流ｾﾝﾀｰ在庫入力F.物流ｾﾝﾀｰ仕入先CD = WG_物流ｾﾝﾀｰ在庫入力.物流ｾﾝﾀｰ仕入先CD"
						xSql = xSql & "   AND G_物流ｾﾝﾀｰ在庫入力F.物流ｾﾝﾀｰCD       = WG_物流ｾﾝﾀｰ在庫入力.移動先物流ｾﾝﾀｰCD"
						xSql = xSql & "   AND G_物流ｾﾝﾀｰ在庫入力F.企業CD           = WG_物流ｾﾝﾀｰ在庫入力.企業CD"
						xSql = xSql & "   AND G_物流ｾﾝﾀｰ在庫入力F.企業食材CD       = WG_物流ｾﾝﾀｰ在庫入力.企業食材CD"
						xSql = xSql & "   AND G_物流ｾﾝﾀｰ在庫入力F.対象年月日       = Convert(Varchar, DateAdd(day, WG_物流ｾﾝﾀｰ在庫入力.新ﾘｰﾄﾞﾀｲﾑ, WG_物流ｾﾝﾀｰ在庫入力.対象年月日), 111)"
						xSql = xSql & "   AND G_物流ｾﾝﾀｰ在庫入力F.入力区分         = WG_物流ｾﾝﾀｰ在庫入力.入力区分"
						xSql = xSql & "   AND G_物流ｾﾝﾀｰ在庫入力F.入出庫区分       = 2"
						xSql = xSql & "   AND G_物流ｾﾝﾀｰ在庫入力F.ﾘｰﾄﾞﾀｲﾑ          = WG_物流ｾﾝﾀｰ在庫入力.新ﾘｰﾄﾞﾀｲﾑ"
						xSql = xSql & " WHERE WG_物流ｾﾝﾀｰ在庫入力.SESSIONID = '" & agstrWKTblData(0, xIdx) & "'"
						xSql = xSql & "   AND WG_物流ｾﾝﾀｰ在庫入力.作成日時  = '" & agstrWKTblData(1, xIdx) & "'"
						xSql = xSql & "   AND WG_物流ｾﾝﾀｰ在庫入力.ID        = " & agstrWKTblData(2, xIdx)
						'SQL実行
						Select Case cfMkArraySearchData(xSql, xTempCnt, xTempTbl, False)
							Case SQL_NG
								objConn.RollbackTrans
								Call csOutputLogTxt(err.number, xMessage & err.Description, "Error","ggf370")
								apintError = 3
								Exit Function
							Case SQL_SUCCESS
								'既存データが存在するのでUPDATE処理を行う
								xSql = ""
								xSql = xSql & "UPDATE G_物流ｾﾝﾀｰ在庫入力F" 
								xSql = xSql & "   SET 数量       = " & agstrWKTblData(23, xIdx)
								xSql = xSql & "     , ﾒﾓ         = '" & agstrWKTblData(25, xIdx) & "'"
								xSql = xSql & "     , ﾕｰｻﾞID     = '" & Trim(CStr(Session("LogonID"))) & "'"
								xSql = xSql & "     , 更新日付   = '" & apstrOutputDate & "'"
								xSql = xSql & " WHERE ID = " & xTempTbl(0, 0)
								'SQL実行
								objconn.execute xSql
								If err <> 0 Then
									objConn.RollbackTrans
									Call csOutputLogTxt(err.number, xMessage & err.Description, "Error","ggf370")
									apintError = 3
									Exit Function
								End if
								
								'既存の移動先IDをセット
								xScopeId_2 = xTempTbl(0, 0)
								
							Case Else
								'既存データが無いのでINSERT処理を実行
								xSql = ""
								xSql = xSql & "INSERT INTO G_物流ｾﾝﾀｰ在庫入力F" 
								xSql = xSql & "     ( 物流ｾﾝﾀｰ仕入先CD" 
								xSql = xSql & "     , 物流ｾﾝﾀｰCD" 
								xSql = xSql & "     ,  企業CD"
								xSql = xSql & "     , 仕入先CD" 
								xSql = xSql & "     , 小口仕入先CD" 
								xSql = xSql & "     , 企業食材CD"
								xSql = xSql & "     , 対象年月" 
								xSql = xSql & "     , 対象年月日" 
								xSql = xSql & "     , 入力区分"
								xSql = xSql & "     , 入出庫区分" 
								xSql = xSql & "     , 数量" 
								xSql = xSql & "     , ﾘｰﾄﾞﾀｲﾑ" 
								xSql = xSql & "     , ﾒﾓ" 
								xSql = xSql & "     , ﾕｰｻﾞID" 
								xSql = xSql & "     , 更新日付"
								xSql = xSql & "     ) "
								xSql = xSql & "SELECT WG_物流ｾﾝﾀｰ在庫入力.物流ｾﾝﾀｰ仕入先CD"
								xSql = xSql & "     , WG_物流ｾﾝﾀｰ在庫入力.移動先物流ｾﾝﾀｰCD"
								xSql = xSql & "     , WG_物流ｾﾝﾀｰ在庫入力.企業CD"
								xSql = xSql & "     , 0"
								xSql = xSql & "     , 0"
								'xSql = xSql & "     , WG_物流ｾﾝﾀｰ在庫入力.仕入先CD"
								'xSql = xSql & "     , ISNULL(WG_物流ｾﾝﾀｰ在庫入力.小口仕入先CD,0)" 
								xSql = xSql & "     , WG_物流ｾﾝﾀｰ在庫入力.企業食材CD" 
								xSql = xSql & "     , LEFT(CONVERT(varchar,DATEADD(DAY,WG_物流ｾﾝﾀｰ在庫入力.新ﾘｰﾄﾞﾀｲﾑ,WG_物流ｾﾝﾀｰ在庫入力.対象年月日),111),7)" 
								xSql = xSql & "     , CONVERT(varchar,DATEADD(DAY,WG_物流ｾﾝﾀｰ在庫入力.新ﾘｰﾄﾞﾀｲﾑ,WG_物流ｾﾝﾀｰ在庫入力.対象年月日),111) " 
								xSql = xSql & "     , WG_物流ｾﾝﾀｰ在庫入力.入力区分" 
								xSql = xSql & "     , 2" 
								xSql = xSql & "     , WG_物流ｾﾝﾀｰ在庫入力.新移動数量" 
								xSql = xSql & "     , WG_物流ｾﾝﾀｰ在庫入力.新ﾘｰﾄﾞﾀｲﾑ" 
								xSql = xSql & "     , WG_物流ｾﾝﾀｰ在庫入力.ﾒﾓ" 
								xSql = xSql & "     , '" & Trim(CStr(Session("LogonID"))) & "'"
								xSql = xSql & "     , '" & apstrOutputDate & "'"
								xSql = xSql & "  FROM WG_物流ｾﾝﾀｰ在庫入力 " 
								xSql = xSql & " WHERE SESSIONID = '" & agstrWKTblData(0, xIdx) & "'"
								xSql = xSql & "   AND 作成日時 = '" & agstrWKTblData(1, xIdx) & "'"
								xSql = xSql & "   AND ID = " & agstrWKTblData(2, xIdx)
								'SQL実行
								objconn.execute xSql
								If err <> 0 Then
									objConn.RollbackTrans
									Call csOutputLogTxt(err.number, xMessage & err.Description, "Error","ggf370")
									apintError = 3
									Exit Function
								End if
								
								'最新のIDを変数に格納
								xSql = ""
								xSql = xSql & ";SELECT SCOPE_IDENTITY() AS SCOPE " 
								Select Case cfGetSearchData(xSql,xScopeId_2,false)
									Case SQL_NG
										objConn.RollbackTrans
										call csOutputLogTxt(err.number, "afUpdate(meisai.asp):" & err.Description & "【SQL】:" & xSql, "Error", "ggf370")
										apintError = SQL_NG
										Exit Function
									Case SQL_DATA_NONE,SQL_DATA_DEL
										objConn.RollbackTrans
										apintError = SQL_DATA_NONE
										Exit Function
								End Select
								
						End Select

						'移動先が0（＝新規）の場合は移動入力データを作成する
						'④移動入力
						'移動元のIDと新移動先のIDで旧移動先データを更新						
						xSql = ""
						xSql = xSql & "UPDATE G_物流ｾﾝﾀｰ移動入力F" 
						xSql = xSql & "   SET 移動先ID = " & xScopeId_2
						xSql = xSql & "     , ﾕｰｻﾞID   = '" & Trim(CStr(Session("LogonID"))) & "'"
						xSql = xSql & "     , 更新日付 = '" & apstrOutputDate & "'"
						xSql = xSql & " WHERE 移動元ID = " & xScopeId_1
						xSql = xSql & "   AND 移動先ID = " & clng(agstrWKTblData(19,xIdx))
						'SQL実行
						objconn.execute xSql
						If err <> 0 Then
							objConn.RollbackTrans
							Call csOutputLogTxt(err.number, xMessage & err.Description, "Error","ggf370")
							apintError = 3
							Exit Function
						End If
						
					End If
				End If
				
				'キー項目入れ換え
				xSessionID            = agstrWKTblData(0,xIdx)
				xSakuseiNichiji       = agstrWKTblData(1,xIdx)
				xButsuryuShiiresakiCd = agstrWKTblData(3,xIdx)
				xButsuryuCd           = agstrWKTblData(4,xIdx)
				xKigyoCd              = agstrWKTblData(5,xIdx)
				xShiiresakiCd         = agstrWKTblData(6,xIdx)
				xKoguchiCd            = agstrWKTblData(7,xIdx)
				xTaisyo               = agstrWKTblData(9,xIdx)
				xNyuryokuKubun        = agstrWKTblData(10,xIdx)
				xNyusyukkoKubun       = agstrWKTblData(11,xIdx)
				xKigyosyokuzaiCd      = agstrWKTblData(12,xIdx)

			End If
		End If
	Next	

	objConn.CommitTrans
	
	'正常終了
	afUpdate = True
	
	
End Function
%>

<%
Function afWkSVFZaikoData()
'************************************************************************
'*  関数名　　: function afWkSVFZaikoData() 
'*  機能概要　: WKデータ作成(SVF用)
'*  引数　　　: 無し
'*  戻り値　　: True:成功 False:失敗
'*  備考　　　:
'*  更新履歴　: Rev 11.3.31 新規作成  by 宮本
'*            : Rev 20.8.12  No.156 イートアンド様ホールディングス化に伴う分社化対応（s-1067） by 松尾
'************************************************************************
	Dim xSql			'SQL文字列
	        
On Error Resume Next

	objConn.Begintrans

	'■ DELETE
	xSql = ""
	xSql = xSql & " DELETE FROM SVG_物流ｾﾝﾀｰ在庫入力"
	xSql = xSql & " FROM SVG_物流ｾﾝﾀｰ在庫入力"
	xSql = xSql & " WHERE SESSIONID = '" & agstrSessionID & "'"
	xSql = xSql &   " AND 作成日時 < '" & apstrSysDate & "'"
	'SQL実行
	objconn.execute xSql
	If err <> 0 Then
		objConn.RollbackTrans
		Call csOutputLogTxt(err.number, "afWkSVFZaikoData(DELETE):" & err.Description, "Error","ggf370")
		Call asMsgHTML("更新に失敗しました","")
		Exit Function
	End If
	
	'■ INSERT
	xSql = ""
	xSql = xSql & "INSERT INTO SVG_物流ｾﾝﾀｰ在庫入力"
	xSql = xSql & "     ( SESSIONID"
	xSql = xSql & "     , 作成日時"
	xSql = xSql & "     , 対象年月"
	xSql = xSql & "     , 物流ｾﾝﾀｰ仕入先CD"
	xSql = xSql & "     , 物流ｾﾝﾀｰCD"
	xSql = xSql & "     , 物流ｾﾝﾀｰ名"
	xSql = xSql & "     , 日付"
	xSql = xSql & "     , 食材CD"
	xSql = xSql & "     , 食材名称"
	xSql = xSql & "     , 規格"
	xSql = xSql & "     , 入力区分CD"
	xSql = xSql & "     , 入力区分名"
	xSql = xSql & "     , 入出庫区分CD"
	xSql = xSql & "     , 入出庫区分名"
	xSql = xSql & "     , 移動元ID"
	xSql = xSql & "     , 移動先ID"
	xSql = xSql & "     , 移動物流ｾﾝﾀｰCD"
	xSql = xSql & "     , 移動物流ｾﾝﾀｰ名"
	xSql = xSql & "     , ﾘｰﾄﾞﾀｲﾑ"
	xSql = xSql & "     , 数量"
	xSql = xSql & "     , 単位"
	xSql = xSql & "     , ﾒﾓ"
	xSql = xSql & "     ) "
	xSql = xSql & "SELECT '" & agstrSessionID & "'"
	xSql = xSql & "     , '" & apstrSysDate & "'"
	xSql = xSql & "     , '" & agstrTaisyoYM & "'"
	xSql = xSql & "     , G_物流ｾﾝﾀｰ在庫入力F.物流ｾﾝﾀｰ仕入先CD"
	xSql = xSql & "     , '" & aglngButsuCd & "'"
	xSql = xSql & "     , M_物流ｾﾝﾀｰ.物流ｾﾝﾀｰ名称"
	xSql = xSql & "     , DAY(G_物流ｾﾝﾀｰ在庫入力F.対象年月日) AS 日付"
	xSql = xSql & "     , G_物流ｾﾝﾀｰ在庫入力F.企業食材CD"
	xSql = xSql & "     , M_業者企業食材.企業食材名称"
	xSql = xSql & "     , M_業者企業食材.規格"
	xSql = xSql & "     , G_物流ｾﾝﾀｰ在庫入力F.入力区分"
	xSql = xSql & "     , (CASE G_物流ｾﾝﾀｰ在庫入力F.入力区分 WHEN '1' THEN '実在庫' WHEN '2' THEN '入庫' WHEN '3' THEN '出庫' WHEN '4' THEN '移動' ELSE '' END) AS 入力区分名"
	xSql = xSql & "     , G_物流ｾﾝﾀｰ在庫入力F.入出庫区分"
	xSql = xSql & "     , M_入出庫区分.入出庫区分名"
	xSql = xSql & "     , (CASE WHEN G_物流ｾﾝﾀｰ在庫入力F.入力区分 = '4' AND G_物流ｾﾝﾀｰ在庫入力F.入出庫区分 = '1' THEN G_物流ｾﾝﾀｰ移動入力F_移動元.移動元ID "
	xSql = xSql & "             WHEN G_物流ｾﾝﾀｰ在庫入力F.入力区分 = '4' AND G_物流ｾﾝﾀｰ在庫入力F.入出庫区分 = '2' THEN G_物流ｾﾝﾀｰ移動入力F_移動先.移動元ID "
	xSql = xSql & "             ELSE NULL END "
	xSql = xSql & "       ) AS 移動元ID"
	xSql = xSql & "     , (CASE WHEN G_物流ｾﾝﾀｰ在庫入力F.入力区分 = '4' AND G_物流ｾﾝﾀｰ在庫入力F.入出庫区分 = '1' THEN G_物流ｾﾝﾀｰ移動入力F_移動元.移動先ID "
	xSql = xSql & "             WHEN G_物流ｾﾝﾀｰ在庫入力F.入力区分 = '4' AND G_物流ｾﾝﾀｰ在庫入力F.入出庫区分 = '2' THEN G_物流ｾﾝﾀｰ移動入力F_移動先.移動先ID "
	xSql = xSql & "             ELSE NULL END "
	xSql = xSql & "       ) AS 移動先ID"
	xSql = xSql & "     , (CASE WHEN G_物流ｾﾝﾀｰ在庫入力F.入力区分 = '4' AND G_物流ｾﾝﾀｰ在庫入力F.入出庫区分 = '1' THEN G_物流ｾﾝﾀｰ在庫入力F_2.物流ｾﾝﾀｰCD "
	xSql = xSql & "             WHEN G_物流ｾﾝﾀｰ在庫入力F.入力区分 = '4' AND G_物流ｾﾝﾀｰ在庫入力F.入出庫区分 = '2' THEN G_物流ｾﾝﾀｰ在庫入力F_3.物流ｾﾝﾀｰCD "
	xSql = xSql & "             ELSE NULL END "
	xSql = xSql & "       ) AS 移動物流ｾﾝﾀｰCD"
	xSql = xSql & "     , (CASE WHEN G_物流ｾﾝﾀｰ在庫入力F.入力区分 = '4' AND G_物流ｾﾝﾀｰ在庫入力F.入出庫区分 = '1' THEN M_物流ｾﾝﾀｰ_2.物流ｾﾝﾀｰ名称 "
	xSql = xSql & "             WHEN G_物流ｾﾝﾀｰ在庫入力F.入力区分 = '4' AND G_物流ｾﾝﾀｰ在庫入力F.入出庫区分 = '2' THEN M_物流ｾﾝﾀｰ_3.物流ｾﾝﾀｰ名称 "
	xSql = xSql & "             ELSE NULL END "
	xSql = xSql & "       ) AS 移動物流ｾﾝﾀｰ名称"	
	xSql = xSql & "     , (CASE WHEN G_物流ｾﾝﾀｰ在庫入力F_2.ID IS NULL THEN G_物流ｾﾝﾀｰ在庫入力F.ﾘｰﾄﾞﾀｲﾑ "
	xSql = xSql & "             ELSE G_物流ｾﾝﾀｰ在庫入力F_2.ﾘｰﾄﾞﾀｲﾑ END "
	xSql = xSql & "       ) AS ﾘｰﾄﾞﾀｲﾑ"
	xSql = xSql & "     , (CASE WHEN G_物流ｾﾝﾀｰ在庫入力F_2.ID IS NULL THEN G_物流ｾﾝﾀｰ在庫入力F.数量 "
	xSql = xSql & "             ELSE G_物流ｾﾝﾀｰ在庫入力F_2.数量 END "
	xSql = xSql & "       ) AS 数量"
	xSql = xSql & "     , M_単位.単位名称 AS 単位"
	xSql = xSql & "     , (CASE WHEN G_物流ｾﾝﾀｰ在庫入力F_2.ID IS NULL THEN G_物流ｾﾝﾀｰ在庫入力F.ﾒﾓ "
	xSql = xSql & "             ELSE G_物流ｾﾝﾀｰ在庫入力F_2.ﾒﾓ END "
	xSql = xSql & "       ) AS メモ "
	xSql = xSql & "  FROM G_物流ｾﾝﾀｰ在庫入力F"
	xSql = xSql & " INNER JOIN"
	xSql = xSql & "       M_業者企業食材"
	xSql = xSql & "    ON G_物流ｾﾝﾀｰ在庫入力F.物流ｾﾝﾀｰ仕入先CD = M_業者企業食材.業者CD"
	xSql = xSql & "   AND G_物流ｾﾝﾀｰ在庫入力F.企業CD = M_業者企業食材.企業CD"
	xSql = xSql & "   AND G_物流ｾﾝﾀｰ在庫入力F.企業食材CD = M_業者企業食材.企業食材CD"
	xSql = xSql & " INNER JOIN"
	xSql = xSql & "       M_企業食材"
	xSql = xSql & "    ON M_業者企業食材.企業CD = M_企業食材.企業CD"
	xSql = xSql & "   AND M_業者企業食材.企業食材CD = M_企業食材.企業食材CD"
	xSql = xSql & "   AND M_業者企業食材.食材ID = M_企業食材.旧食材ID"
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       M_単位"
	xSql = xSql & "    ON M_業者企業食材.単価単位 = M_単位.単位CD"
	xSql = xSql & " INNER JOIN"
	xSql = xSql & "       M_仕入先"
	xSql = xSql & "    ON G_物流ｾﾝﾀｰ在庫入力F.物流ｾﾝﾀｰ仕入先CD = M_仕入先.仕入先CD"
	xSql = xSql & " INNER JOIN"
	xSql = xSql & "       M_物流ｾﾝﾀｰ"
	xSql = xSql & "    ON G_物流ｾﾝﾀｰ在庫入力F.物流ｾﾝﾀｰ仕入先CD = M_物流ｾﾝﾀｰ.仕入先CD"
	xSql = xSql & "   AND G_物流ｾﾝﾀｰ在庫入力F.物流ｾﾝﾀｰCD = M_物流ｾﾝﾀｰ.物流ｾﾝﾀｰCD"
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       M_入出庫区分"
	xSql = xSql & "    ON G_物流ｾﾝﾀｰ在庫入力F.入力区分 = M_入出庫区分.入力区分"
	xSql = xSql & "   AND G_物流ｾﾝﾀｰ在庫入力F.入出庫区分 = M_入出庫区分.入出庫区分"
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       G_物流ｾﾝﾀｰ移動入力F AS G_物流ｾﾝﾀｰ移動入力F_移動元"
	xSql = xSql & "    ON G_物流ｾﾝﾀｰ在庫入力F.ID = G_物流ｾﾝﾀｰ移動入力F_移動元.移動元ID"
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       (SELECT * "
	xSql = xSql & "          FROM G_物流ｾﾝﾀｰ在庫入力F "
	If (cint(agintComType) = cint(CON_SIIRE)) Then
		'仕入先ログイン時
		xSql = xSql & "         WHERE G_物流ｾﾝﾀｰ在庫入力F.物流ｾﾝﾀｰ仕入先CD =" & aglngKigyoCd
		xSql = xSql & "           AND G_物流ｾﾝﾀｰ在庫入力F.企業CD IN(SELECT DISTINCT 企業CD FROM M_物流ｾﾝﾀｰ営業所店舗関連 WHERE 仕入先CD =" & aglngKigyoCd & ") "
	Else
		'企業ログイン時
		If aglngKigyoCd = P_CON_BUTSURYU_KIGYO_CODE Then
			xSql = xSql & "         WHERE G_物流ｾﾝﾀｰ在庫入力F.物流ｾﾝﾀｰ仕入先CD IN(SELECT DISTINCT 仕入先CD FROM M_物流ｾﾝﾀｰ営業所店舗関連 WHERE 企業CD IN (SELECT DISTINCT 新企業CD "
			xSql = xSql & "                                                                                                                                 FROM MNT_物流ｾﾝﾀｰ利用企業CD切替 WITH(NOLOCK) "
			xSql = xSql & "                                                                                                                              ) "
			xSql = xSql & "                                                      ) "
		Else
			xSql = xSql & "         WHERE G_物流ｾﾝﾀｰ在庫入力F.物流ｾﾝﾀｰ仕入先CD IN(SELECT DISTINCT 仕入先CD FROM M_物流ｾﾝﾀｰ営業所店舗関連 WHERE 企業CD =" & aglngKigyoCd & ")"
		End If
		xSql = xSql & "           AND G_物流ｾﾝﾀｰ在庫入力F.企業CD =" & aglngKigyoCd
	End If	
	xSql = xSql & "           AND G_物流ｾﾝﾀｰ在庫入力F.入力区分 = '4'"
	xSql = xSql & "           AND G_物流ｾﾝﾀｰ在庫入力F.入出庫区分 = '2'"
	xSql = xSql & "           AND G_物流ｾﾝﾀｰ在庫入力F.数量 IS NOT NULL "
	xSql = xSql & "           AND G_物流ｾﾝﾀｰ在庫入力F.物流ｾﾝﾀｰCD <> '" & aglngButsuCd & "' "
	xSql = xSql & "       )  AS G_物流ｾﾝﾀｰ在庫入力F_2 "
	xSql = xSql & "    ON G_物流ｾﾝﾀｰ在庫入力F_2.ID = G_物流ｾﾝﾀｰ移動入力F_移動元.移動先ID "
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       M_物流ｾﾝﾀｰ AS M_物流ｾﾝﾀｰ_2 "
	xSql = xSql & "    ON G_物流ｾﾝﾀｰ在庫入力F_2.物流ｾﾝﾀｰ仕入先CD = M_物流ｾﾝﾀｰ_2.仕入先CD "
	xSql = xSql & "   AND G_物流ｾﾝﾀｰ在庫入力F_2.物流ｾﾝﾀｰCD = M_物流ｾﾝﾀｰ_2.物流ｾﾝﾀｰCD "
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       G_物流ｾﾝﾀｰ移動入力F AS G_物流ｾﾝﾀｰ移動入力F_移動先"
	xSql = xSql & "    ON G_物流ｾﾝﾀｰ在庫入力F.ID = G_物流ｾﾝﾀｰ移動入力F_移動先.移動先ID"
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       (SELECT * "
	xSql = xSql & "          FROM G_物流ｾﾝﾀｰ在庫入力F "
	If (cint(agintComType) = cint(CON_SIIRE)) Then
		'仕入先ログイン時
		xSql = xSql & "         WHERE G_物流ｾﾝﾀｰ在庫入力F.物流ｾﾝﾀｰ仕入先CD =" & aglngKigyoCd
		xSql = xSql & "           AND G_物流ｾﾝﾀｰ在庫入力F.企業CD IN(SELECT DISTINCT 企業CD FROM M_物流ｾﾝﾀｰ営業所店舗関連 WHERE 仕入先CD =" & aglngKigyoCd & ") "
	Else
		'企業ログイン時
		If aglngKigyoCd = P_CON_BUTSURYU_KIGYO_CODE Then
			xSql = xSql & "         WHERE G_物流ｾﾝﾀｰ在庫入力F.物流ｾﾝﾀｰ仕入先CD IN(SELECT DISTINCT 仕入先CD FROM M_物流ｾﾝﾀｰ営業所店舗関連 WHERE 企業CD IN (SELECT DISTINCT 新企業CD "
			xSql = xSql & "                                                                                                                                 FROM MNT_物流ｾﾝﾀｰ利用企業CD切替 WITH(NOLOCK) "
			xSql = xSql & "                                                                                                                              ) "
			xSql = xSql & "                                                      ) "
		Else
			xSql = xSql & "         WHERE G_物流ｾﾝﾀｰ在庫入力F.物流ｾﾝﾀｰ仕入先CD IN(SELECT DISTINCT 仕入先CD FROM M_物流ｾﾝﾀｰ営業所店舗関連 WHERE 企業CD =" & aglngKigyoCd & ")"
		End If
		xSql = xSql & "           AND G_物流ｾﾝﾀｰ在庫入力F.企業CD =" & aglngKigyoCd
	End If
	xSql = xSql & "           AND G_物流ｾﾝﾀｰ在庫入力F.入力区分 = '4'"
	xSql = xSql & "           AND G_物流ｾﾝﾀｰ在庫入力F.入出庫区分 = '1'"
	xSql = xSql & "           AND G_物流ｾﾝﾀｰ在庫入力F.数量 IS NOT NULL "
	xSql = xSql & "           AND G_物流ｾﾝﾀｰ在庫入力F.物流ｾﾝﾀｰCD <> '" & aglngButsuCd & "' "
	xSql = xSql & "       )  AS G_物流ｾﾝﾀｰ在庫入力F_3 "
	xSql = xSql & "    ON G_物流ｾﾝﾀｰ在庫入力F_3.ID = G_物流ｾﾝﾀｰ移動入力F_移動先.移動元ID "
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       M_物流ｾﾝﾀｰ AS M_物流ｾﾝﾀｰ_3 "
	xSql = xSql & "    ON G_物流ｾﾝﾀｰ在庫入力F_3.物流ｾﾝﾀｰ仕入先CD = M_物流ｾﾝﾀｰ_3.仕入先CD "
	xSql = xSql & "   AND G_物流ｾﾝﾀｰ在庫入力F_3.物流ｾﾝﾀｰCD = M_物流ｾﾝﾀｰ_3.物流ｾﾝﾀｰCD "
	If aglngToriShiwakeCd <> "NOSELECT" Then
		xSql = xSql & " INNER JOIN"
		xSql = xSql & "       (SELECT 食材CD"
		xSql = xSql & "          FROM M_仕分ｸﾞﾙｰﾌﾟ設定_物流ｾﾝﾀｰ在庫"
		xSql = xSql & "         WHERE 物流ｾﾝﾀｰ仕入先CD = " & aglngToriShiireCd
		xSql = xSql & "           AND 物流ｾﾝﾀｰCD = " & agstrToriButsuCd
		xSql = xSql & "           AND 仕分ｸﾞﾙｰﾌﾟCD = " & aglngToriShiwakeCd
		xSql = xSql & "       ) WK_仕分ｸﾞﾙｰﾌﾟ"
		xSql = xSql & "    ON G_物流ｾﾝﾀｰ在庫入力F.企業食材CD = WK_仕分ｸﾞﾙｰﾌﾟ.食材CD"
	End If
	xSql = xSql & " WHERE G_物流ｾﾝﾀｰ在庫入力F.物流ｾﾝﾀｰCD =" & aglngButsuCd
	IF (cint(agintComType) = cint(CON_SIIRE)) Then
		'仕入先ログイン時
		xSql = xSql & "   AND G_物流ｾﾝﾀｰ在庫入力F.物流ｾﾝﾀｰ仕入先CD =" & aglngKigyoCd
		xSql = xSql & "   AND G_物流ｾﾝﾀｰ在庫入力F.企業CD IN(SELECT DISTINCT 企業CD FROM M_物流ｾﾝﾀｰ営業所店舗関連 WHERE 仕入先CD =" & aglngKigyoCd & ")"
		If (agstrFoodCdFrom <> "") Then
			'食材CD_FROM入力時
			xSql = xSql & "   AND M_業者企業食材.業者食材CD >= '" & agstrFoodCdFrom & "'"
		End If
		If (agstrFoodTo <> "") Then
			'食材CD_TO入力時
			xSql = xSql & "   AND M_業者企業食材.業者食材CD <= '" & agstrFoodTo & "'"
		End If
		If (agstrFoodName <> "") Then
			'食材名称入力時
			xSql = xSql & "   AND M_業者企業食材.業者食材名称 LIKE '%"& agstrFoodName &"%'"
		End If
	Else
		'企業ログイン時
		If aglngKigyoCd = P_CON_BUTSURYU_KIGYO_CODE Then
			xSql = xSql & "   AND G_物流ｾﾝﾀｰ在庫入力F.物流ｾﾝﾀｰ仕入先CD IN(SELECT DISTINCT 仕入先CD FROM M_物流ｾﾝﾀｰ営業所店舗関連 WHERE 企業CD IN (SELECT DISTINCT 新企業CD "
			xSql = xSql & "                                                                                                                         FROM MNT_物流ｾﾝﾀｰ利用企業CD切替 WITH(NOLOCK) "
			xSql = xSql & "                                                                                                                      ) "
			xSql = xSql & "                                              ) "
		Else
			xSql = xSql & "   AND G_物流ｾﾝﾀｰ在庫入力F.物流ｾﾝﾀｰ仕入先CD IN(SELECT DISTINCT 仕入先CD FROM M_物流ｾﾝﾀｰ営業所店舗関連 WHERE 企業CD =" & aglngKigyoCd & ")"
		End If
		xSql = xSql & "   AND G_物流ｾﾝﾀｰ在庫入力F.企業CD =" & aglngKigyoCd
		If (agstrFoodCdFrom <> "") Then
			'食材CD_FROM入力時
			xSql = xSql & "   AND M_業者企業食材.企業食材CD >= '" & agstrFoodCdFrom & "'"
		End If
		If (agstrFoodTo <> "") Then
			'食材CD_TO入力時
			xSql = xSql & "   AND M_業者企業食材.企業食材CD <= '" & agstrFoodTo & "'"
		End If
		If (agstrFoodName <> "") Then
			'食材名称入力時
			xSql = xSql & "   AND M_業者企業食材.企業食材名称 LIKE '%"& agstrFoodName &"%'"
		End If
	End If
	
	If agstrTaisyoYMFlg = "0" Then
		xSql = xSql & "   AND G_物流ｾﾝﾀｰ在庫入力F.対象年月日 = '" & agstrTaisyoYMD & "' "
	Else
		xSql = xSql & "   AND SUBSTRING(G_物流ｾﾝﾀｰ在庫入力F.対象年月日,1,7) = '" & agstrTaisyoYM & "' "
	End If
	If agintNyuryoku = 1 or agintNyuryoku = 4 Then 
		'実在庫、移動の場合は入力区分のみで絞り込む
		xSql = xSql & "   AND G_物流ｾﾝﾀｰ在庫入力F.入力区分 = " & agintNyuryoku
	ElseIf agintNyuryoku = 2 or agintNyuryoku = 3 Then
		'入庫、出庫の場合は入力区分、入出庫区分で絞り込む
		xSql = xSql & "   AND G_物流ｾﾝﾀｰ在庫入力F.入力区分 = " & agintNyuryoku
		if (agstrNyusyukko <> "NOSELECT") Then
		'入出庫区分が選択なしの場合は絞り込まない
			xSql = xSql & "   AND G_物流ｾﾝﾀｰ在庫入力F.入出庫区分 = " & agstrNyusyukko
		End If
	End If
	If (agstrDaibunruiCd <> "NOSELECT") Then
		'大分類CD選択時
		xSql = xSql & "   AND M_企業食材.大分類CD = " & agstrDaibunruiCd
	End If
	If (cint(agintComType) <> cint(CON_SIIRE) AND aglngShiireCd <> "NOSELECT") Then
		'仕入先以外ログイン時
		IF (agintShiireKbn = 0) Then
			'仕入先区分 = 0
			xSql = xSql & "   AND G_物流ｾﾝﾀｰ在庫入力F.仕入先CD = " & aglngShiireCd
		ElseIf (agintShiireKbn = 1) Then
			'仕入先区分 = 1（小口仕入先）
			xSql = xSql & "   AND G_物流ｾﾝﾀｰ在庫入力F.小口仕入先CD = " & aglngShiireCd
		End If
	End If
	If (agstrLocEigyoCd <> "NOSELECT") Then
		'ﾛｹｰｼｮﾝ選択時の場合
		xSql = xSql & "   AND M_業者企業食材.業者食材CD IN(SELECT 業者食材CD FROM M_ﾛｹｰｼｮﾝ設定 WHERE 仕入先CD =" & aglngButsuShiireCd & " AND 営業所CD =" & agstrLocEigyoCd & ") "
	End If
	xSql = xSql & "   AND G_物流ｾﾝﾀｰ在庫入力F.数量 IS NOT NULL "

	'SQL実行
	objConn.EXECUTE xSql
	If err<>0 then
		objConn.RollbackTrans
		'ﾒｯｾｰｼﾞ表示
		Call csOutputLogTxt(err.number, "afWkSVFZaikoData(meisai.asp):" & err.Description & "【SQL】:" & xSql, "Error", "ggf370")
		apintError = SQL_NG
		Exit Function
	End If
			
	objConn.CommitTrans

	'正常終了
	afWkSVFZaikoData = True

End Function
%>

<%
Sub asPreKensaku()
'************************************************************************
'*  関数名		: Sub asPreKensaku()
'*  機能概要	: SQL文作成(検索時)
'*  引数		: 無し
'*  備考		:
'*  更新履歴	: 2011/03/31 Rev 11.3.31 新規作成  by 宮本
'************************************************************************
	Dim xSql			'SQL文字列
	        
	xSql = ""
	xSql = xSql & "SELECT SESSIONID"
	xSql = xSql & "     , 作成日時"
	xSql = xSql & "     , ID"
	xSql = xSql & "     , 物流ｾﾝﾀｰ仕入先CD"
	xSql = xSql & "     , 物流ｾﾝﾀｰCD"
	xSql = xSql & "     , 企業CD"
	xSql = xSql & "     , 仕入先CD"
	xSql = xSql & "     , ISNULL(小口仕入先CD,0) AS 小口仕入先CD"
	xSql = xSql & "     , 仕入先名称"
	xSql = xSql & "     , 対象年月日"
	xSql = xSql & "     , 入力区分"
	xSql = xSql & "     , 入出庫区分"
	xSql = xSql & "     , 企業食材CD"
	xSql = xSql & "     , 企業食材名称"
	xSql = xSql & "     , 規格"
	xSql = xSql & "     , 単価単位"
	xSql = xSql & "     , 理論在庫"
	xSql = xSql & "     , 数量"
	xSql = xSql & "     , 移動元ID"
	xSql = xSql & "     , 移動先ID"
	xSql = xSql & "     , 移動先物流ｾﾝﾀｰCD"
	xSql = xSql & "     , 移動先物流ｾﾝﾀｰ名"
	xSql = xSql & "     , 旧移動数量"
	xSql = xSql & "     , 新移動数量"
	xSql = xSql & "     , ﾘｰﾄﾞﾀｲﾑ"
	xSql = xSql & "     , ﾒﾓ"
	xSql = xSql & "     , (CASE WHEN 仕入先CD = 0 AND ISNULL(小口仕入先CD, 0) = 0 THEN 2 WHEN 仕入先CD = 0 AND ISNULL(小口仕入先CD, 0) <> 0 THEN 1 ELSE 0 END) AS order_1 "
	xSql = xSql & "  FROM WG_物流ｾﾝﾀｰ在庫入力"
	xSql = xSql & " WHERE SESSIONID ='" & agstrSessionID & "'"
	xSql = xSql & "   AND 作成日時 ='" & apstrSysDate & "'"
	xSql = xSql & " ORDER BY"
	If agintOrder = 1 Then
		xSql = xSql & "       order_1"
		xSql = xSql & "     , 仕入先CD"
		xSql = xSql & "     , 小口仕入先CD"
		xSql = xSql & "     , 企業食材CD"
	Else
		xSql = xSql & "       企業食材CD"
	End If
	xSql = xSql & "     , 物流ｾﾝﾀｰCD"

	'検索開始レコード位置設定
	agintRcdNum = Request("hidRcdNumber")
	'SQL実行
	agblnResultFlg = cfMkSearchTbl(xSql, agintKensakuHoukou, Cint(agintHyoujiKensu), agintRcdNum, aglngTotalData, agstrTblData, False)
	Select Case agblnResultFlg
		Case SQL_DATA_NONE,SQL_DATA_DEL
			agRecCnt=-1
			apintError = SQL_DATA_NONE
		Case SQL_NG
			Call csOutputLogTxt(err.number, "asPreKensaku(meisai.asp):" & err.Description & "【SQL】:" & xSql, "Error", "ggf370")
			apintError = SQL_NG
			Exit Sub
	End Select
	
End Sub
%>

<%
Sub asPreKensakuIdou()
'************************************************************************
'*  関数名		: Sub asPreKensakuIdou() 
'*  機能概要	: SQL文作成(検索時：移動用)
'*  引数		: 無し
'*  備考		:
'*  更新履歴	: Rev 11.3.31 新規作成  by 宮本
'************************************************************************
	Dim xSql			'SQL文字列
	Dim xResult				'戻り値
	Dim xTempTaisyoCd()
	Dim xWkCnt
	Dim xIdx
	        
	xSql = ""
	xSql = xSql & "SELECT DISTINCT "
	xSql = xSql & "       企業CD "
	xSql = xSql & "     , 仕入先CD "
	xSql = xSql & "     , ISNULL(小口仕入先CD, 0) AS 小口仕入先CD "
	xSql = xSql & "     , 企業食材CD "
	xSql = xSql & "     , (CASE WHEN 仕入先CD = 0 AND ISNULL(小口仕入先CD, 0) = 0 THEN 2 WHEN 仕入先CD = 0 AND ISNULL(小口仕入先CD, 0) <> 0 THEN 1 ELSE 0 END) AS order_1 "
	xSql = xSql & "  FROM WG_物流ｾﾝﾀｰ在庫入力 "
	xSql = xSql & " WHERE SESSIONID = '" & agstrSessionID & "'"
	xSql = xSql & "   AND 作成日時 = '" & apstrSysDate & "'"
	xSql = xSql & " ORDER BY"
	If agintOrder = 1 Then
		xSql = xSql & "       order_1"
		xSql = xSql & "     , 仕入先CD"
		xSql = xSql & "     , 小口仕入先CD"
		xSql = xSql & "     , 企業食材CD"
	Else
		xSql = xSql & "       企業食材CD"
	End If
	
	'検索開始レコード位置設定
	agintRcdNum = Request("hidRcdNumber")
	'SQL実行
    xResult = cfMkSearchTbl(xSql, agintKensakuHoukou, Cint(agintHyoujiKensu), agintRcdNum, aglngTotalData, xTempTaisyoCd, False)
    Select Case xResult   
		Case SQL_NG
			apintError = SQL_NG
			Call csOutputLogTxt(err.number, "asPreKensakuIdou(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error", "ggf370")
		    Exit Sub
		Case SQL_DATA_NONE
			apintError = SQL_DATA_NONE
		    Exit Sub
    End Select
		
	xSql = ""
	xSql = xSql & "SELECT SESSIONID"
	xSql = xSql & "     , 作成日時"
	xSql = xSql & "     , ID"
	xSql = xSql & "     , 物流ｾﾝﾀｰ仕入先CD"
	xSql = xSql & "     , 物流ｾﾝﾀｰCD"
	xSql = xSql & "     , 企業CD"
	xSql = xSql & "     , 仕入先CD"
	xSql = xSql & "     , ISNULL(小口仕入先CD,0) AS 小口仕入先CD"
	xSql = xSql & "     , 仕入先名称"
	xSql = xSql & "     , 対象年月日"
	xSql = xSql & "     , 入力区分"
	xSql = xSql & "     , 入出庫区分"
	xSql = xSql & "     , 企業食材CD"
	xSql = xSql & "     , 企業食材名称"
	xSql = xSql & "     , 規格"
	xSql = xSql & "     , 単価単位"
	xSql = xSql & "     , 理論在庫"
	xSql = xSql & "     , 数量"
	xSql = xSql & "     , 移動元ID"
	xSql = xSql & "     , 移動先ID"
	xSql = xSql & "     , 移動先物流ｾﾝﾀｰCD"
	xSql = xSql & "     , 移動先物流ｾﾝﾀｰ名"
	xSql = xSql & "     , 旧移動数量"
	xSql = xSql & "     , 新移動数量"
	xSql = xSql & "     , ﾘｰﾄﾞﾀｲﾑ"
	xSql = xSql & "     , ﾒﾓ"
	xSql = xSql & "     , (CASE WHEN 仕入先CD = 0 AND ISNULL(小口仕入先CD, 0) = 0 THEN 2 WHEN 仕入先CD = 0 AND ISNULL(小口仕入先CD, 0) <> 0 THEN 1 ELSE 0 END) AS order_1"
	xSql = xSql & "     , 新ﾘｰﾄﾞﾀｲﾑ"
	xSql = xSql & "  FROM WG_物流ｾﾝﾀｰ在庫入力 "
	xSql = xSql & " WHERE SESSIONID ='" & agstrSessionID & "'"
	xSql = xSql & "   AND 作成日時 ='" & apstrSysDate & "'"
    xSql = xSql & "   AND ("
    for xIdx = 0 to ubound(xTempTaisyoCd,2)    '上のSQLにて取得した企業CD、仕入先CD、小口仕入先CD、企業食材CDにて絞込み
		if xIdx <> 0 then
			xSql = xSql & " OR "
		end if		
	    xSql = xSql & "   (企業CD =" & xTempTaisyoCd(0,xIdx)
	    xSql = xSql & "   AND 仕入先CD =" & xTempTaisyoCd(1,xIdx)
	    xSql = xSql & "   AND ISNULL(小口仕入先CD,0) =" & xTempTaisyoCd(2,xIdx)
	    xSql = xSql & "   AND 企業食材CD ='" & xTempTaisyoCd(3,xIdx) & "')"
    next 
    xSql = xSql & "       )"
	xSql = xSql & " ORDER BY"
	If agintOrder = 1 Then
		xSql = xSql & "       order_1"
		xSql = xSql & "     , 仕入先CD"
		xSql = xSql & "     , 小口仕入先CD"
		xSql = xSql & "     , 企業食材CD"
	Else
		xSql = xSql & "       企業食材CD"
	End If
	xSql = xSql & "     , 物流ｾﾝﾀｰCD"

	'SQL実行
	xResult = cfMkArraySearchData(xSql, xWkCnt, agstrTblData, False)
	Select Case xResult
		Case SQL_NG
			Call csOutputLogTxt(err.number, "asPreKensaku(meisai.asp):" & err.Description & "【SQL】:" & xSql, "Error", "ggf370")
			apintError = SQL_NG
			Exit Sub
		Case SQL_DATA_NONE,SQL_DATA_DEL
			agRecCnt=-1
			apintError = SQL_DATA_NONE
			Exit Sub
	End Select	
	
End Sub
%>

<%
Function asSet_DownLoadFile
'************************************************************************
'*  関数名　　: Function asSet_DownLoadFile 
'*  版数　　　: 11.3.31
'*  機能概要　: CSVﾌｧｲﾙの取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2011/03/31 Rev 11.3.31 新規作成  by 宮本
'*            : Rev 20.8.12  No.156 イートアンド様ホールディングス化に伴う分社化対応（s-1067） by 松尾
'************************************************************************
Dim xHed
Dim xCsv
Dim xDlData()
Dim xCnt
Dim xRow
Dim xCol
Dim xSql

On Error Resume Next

	asSet_DownLoadFile = False
	
	'UL/DLフォーマット改変
	xHed=""
    xHed = xHed & "対象年月"
    xHed = xHed & ",物流ｾﾝﾀｰ仕入先ＣＤ"
    xHed = xHed & ",物流ｾﾝﾀｰ仕入先名"
    xHed = xHed & ",物流ｾﾝﾀｰＣＤ"
    xHed = xHed & ",物流ｾﾝﾀｰ名"
    xHed = xHed & ",日付"
    xHed = xHed & ",食材ｺｰﾄﾞ"
    xHed = xHed & ",食材名称"
    xHed = xHed & ",規格"
    xHed = xHed & ",入力区分ＣＤ"
    xHed = xHed & ",入力区分名"
    xHed = xHed & ",入出庫区分ＣＤ"
    xHed = xHed & ",入出庫区分名"
    xHed = xHed & ",移動先(元)物流ｾﾝﾀｰＣＤ"
    xHed = xHed & ",移動先(元)物流ｾﾝﾀｰ名"
    xHed = xHed & ",ﾘｰﾄﾞﾀｲﾑ"
    xHed = xHed & ",入力数量"
    xHed = xHed & ",単位"
    xHed = xHed & ",メモ"
    
	'SQL文作成
	xSql = ""
	xSql = xSql & "SELECT '" & agstrTaisyoYM & "'"
	xSql = xSql & "     , G_物流ｾﾝﾀｰ在庫入力F.物流ｾﾝﾀｰ仕入先CD"
	xSql = xSql & "     , M_仕入先.仕入先名称"
	xSql = xSql & "     , '" & aglngButsuCd & "'"
	xSql = xSql & "     , M_物流ｾﾝﾀｰ.物流ｾﾝﾀｰ名称"
	xSql = xSql & "     , G_物流ｾﾝﾀｰ在庫入力F.対象年月日"
	xSql = xSql & "     , '[' + G_物流ｾﾝﾀｰ在庫入力F.企業食材CD + ']'"
	xSql = xSql & "     , M_業者企業食材.企業食材名称"
	xSql = xSql & "     , M_業者企業食材.規格"
	xSql = xSql & "     , G_物流ｾﾝﾀｰ在庫入力F.入力区分"
	xSql = xSql & "     , (CASE G_物流ｾﾝﾀｰ在庫入力F.入力区分 WHEN '1' THEN '実在庫' WHEN '2' THEN '入庫' WHEN '3' THEN '出庫' WHEN '4' THEN '移動' ELSE '' END)"
	xSql = xSql & "     , G_物流ｾﾝﾀｰ在庫入力F.入出庫区分"
	xSql = xSql & "     , M_入出庫区分.入出庫区分名 AS 入出庫区分名"
	xSql = xSql & "     , (CASE WHEN G_物流ｾﾝﾀｰ在庫入力F.入力区分 = '4' AND G_物流ｾﾝﾀｰ在庫入力F.入出庫区分 = '1' THEN G_物流ｾﾝﾀｰ在庫入力F_2.物流ｾﾝﾀｰCD "
	xSql = xSql & "             WHEN G_物流ｾﾝﾀｰ在庫入力F.入力区分 = '4' AND G_物流ｾﾝﾀｰ在庫入力F.入出庫区分 = '2' THEN G_物流ｾﾝﾀｰ在庫入力F_3.物流ｾﾝﾀｰCD "
	xSql = xSql & "             ELSE NULL END "
	xSql = xSql & "       ) AS 移動元移動先CD"
	xSql = xSql & "     , (CASE WHEN G_物流ｾﾝﾀｰ在庫入力F.入力区分 = '4' AND G_物流ｾﾝﾀｰ在庫入力F.入出庫区分 = '1' THEN M_物流ｾﾝﾀｰ_2.物流ｾﾝﾀｰ名称 "
	xSql = xSql & "             WHEN G_物流ｾﾝﾀｰ在庫入力F.入力区分 = '4' AND G_物流ｾﾝﾀｰ在庫入力F.入出庫区分 = '2' THEN M_物流ｾﾝﾀｰ_3.物流ｾﾝﾀｰ名称 "
	xSql = xSql & "             ELSE NULL END "
	xSql = xSql & "       ) AS 移動元移動先名称"
	xSql = xSql & "     , (CASE WHEN G_物流ｾﾝﾀｰ在庫入力F_2.ID IS NULL THEN G_物流ｾﾝﾀｰ在庫入力F.ﾘｰﾄﾞﾀｲﾑ "
	xSql = xSql & "             ELSE G_物流ｾﾝﾀｰ在庫入力F_2.ﾘｰﾄﾞﾀｲﾑ END "
	xSql = xSql & "       ) AS ﾘｰﾄﾞﾀｲﾑ"
	xSql = xSql & "     , (CASE WHEN G_物流ｾﾝﾀｰ在庫入力F_2.ID IS NULL THEN G_物流ｾﾝﾀｰ在庫入力F.数量 "
	xSql = xSql & "        ELSE G_物流ｾﾝﾀｰ在庫入力F_2.数量 END "
	xSql = xSql & "       ) AS 入力数量"
	xSql = xSql & "     , M_単位.単位名称 AS 単位"
	xSql = xSql & "     , (CASE WHEN G_物流ｾﾝﾀｰ在庫入力F_2.ID IS NULL THEN G_物流ｾﾝﾀｰ在庫入力F.ﾒﾓ "
	xSql = xSql & "             ELSE G_物流ｾﾝﾀｰ在庫入力F_2.ﾒﾓ END"
	xSql = xSql & "       ) AS メモ "
	xSql = xSql & "  FROM G_物流ｾﾝﾀｰ在庫入力F"
	xSql = xSql & " INNER JOIN"
	xSql = xSql & "       M_業者企業食材"
	xSql = xSql & "    ON G_物流ｾﾝﾀｰ在庫入力F.物流ｾﾝﾀｰ仕入先CD = M_業者企業食材.業者CD"
	xSql = xSql & "   AND G_物流ｾﾝﾀｰ在庫入力F.企業CD = M_業者企業食材.企業CD"
	xSql = xSql & "   AND G_物流ｾﾝﾀｰ在庫入力F.企業食材CD = M_業者企業食材.企業食材CD"
	xSql = xSql & " INNER JOIN"
	xSql = xSql & "       M_企業食材"
	xSql = xSql & "    ON M_業者企業食材.企業CD = M_企業食材.企業CD"
	xSql = xSql & "   AND M_業者企業食材.企業食材CD = M_企業食材.企業食材CD"
	xSql = xSql & "   AND M_業者企業食材.食材ID = M_企業食材.旧食材ID"
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       M_単位"
	xSql = xSql & "    ON M_業者企業食材.単価単位 = M_単位.単位CD "
	xSql = xSql & " INNER JOIN"
	xSql = xSql & "       M_仕入先"
	xSql = xSql & "    ON G_物流ｾﾝﾀｰ在庫入力F.物流ｾﾝﾀｰ仕入先CD = M_仕入先.仕入先CD"
	xSql = xSql & " INNER JOIN"
	xSql = xSql & "       M_物流ｾﾝﾀｰ"
	xSql = xSql & "    ON G_物流ｾﾝﾀｰ在庫入力F.物流ｾﾝﾀｰ仕入先CD = M_物流ｾﾝﾀｰ.仕入先CD"
	xSql = xSql & "   AND G_物流ｾﾝﾀｰ在庫入力F.物流ｾﾝﾀｰCD = M_物流ｾﾝﾀｰ.物流ｾﾝﾀｰCD"
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       M_入出庫区分"
	xSql = xSql & "    ON G_物流ｾﾝﾀｰ在庫入力F.入力区分 = M_入出庫区分.入力区分"
	xSql = xSql & "   AND G_物流ｾﾝﾀｰ在庫入力F.入出庫区分 = M_入出庫区分.入出庫区分"
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       G_物流ｾﾝﾀｰ移動入力F AS G_物流ｾﾝﾀｰ移動入力F_移動元"
	xSql = xSql & "    ON G_物流ｾﾝﾀｰ在庫入力F.ID = G_物流ｾﾝﾀｰ移動入力F_移動元.移動元ID"
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       (SELECT *"
	xSql = xSql & "          FROM G_物流ｾﾝﾀｰ在庫入力F"
	If (cint(agintComType) = cint(CON_SIIRE)) Then
		'仕入先ログイン時
		xSql = xSql & "         WHERE G_物流ｾﾝﾀｰ在庫入力F.物流ｾﾝﾀｰ仕入先CD =" & aglngKigyoCd
		xSql = xSql & "	          AND G_物流ｾﾝﾀｰ在庫入力F.企業CD IN(SELECT DISTINCT 企業CD FROM M_物流ｾﾝﾀｰ営業所店舗関連 WHERE 仕入先CD =" & aglngKigyoCd & ")"
	Else
		'企業ログイン時
		If aglngKigyoCd = P_CON_BUTSURYU_KIGYO_CODE Then
			xSql = xSql & "         WHERE G_物流ｾﾝﾀｰ在庫入力F.物流ｾﾝﾀｰ仕入先CD IN(SELECT DISTINCT 仕入先CD FROM M_物流ｾﾝﾀｰ営業所店舗関連 WHERE 企業CD IN (SELECT DISTINCT 新企業CD "
			xSql = xSql & "                                                                                                                                 FROM MNT_物流ｾﾝﾀｰ利用企業CD切替 WITH(NOLOCK) "
			xSql = xSql & "                                                                                                                              ) "
			xSql = xSql & "                                                      ) "
		Else
			xSql = xSql & "         WHERE G_物流ｾﾝﾀｰ在庫入力F.物流ｾﾝﾀｰ仕入先CD IN(SELECT DISTINCT 仕入先CD FROM M_物流ｾﾝﾀｰ営業所店舗関連 WHERE 企業CD =" & aglngKigyoCd & ")"
		End If
		xSql = xSql & "           AND G_物流ｾﾝﾀｰ在庫入力F.企業CD =" & aglngKigyoCd
	End If
	xSql = xSql & "           AND G_物流ｾﾝﾀｰ在庫入力F.入力区分 = '4'"
	xSql = xSql & "           AND G_物流ｾﾝﾀｰ在庫入力F.入出庫区分 = '2'"
	xSql = xSql & "           AND G_物流ｾﾝﾀｰ在庫入力F.数量 IS NOT NULL "
	xSql = xSql & "           AND G_物流ｾﾝﾀｰ在庫入力F.物流ｾﾝﾀｰCD <> '" & aglngButsuCd & "' "
	xSql = xSql & "       ) AS G_物流ｾﾝﾀｰ在庫入力F_2 "
	xSql = xSql & "    ON G_物流ｾﾝﾀｰ在庫入力F_2.ID = G_物流ｾﾝﾀｰ移動入力F_移動元.移動先ID "
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       M_物流ｾﾝﾀｰ AS M_物流ｾﾝﾀｰ_2 "
	xSql = xSql & "    ON G_物流ｾﾝﾀｰ在庫入力F_2.物流ｾﾝﾀｰ仕入先CD = M_物流ｾﾝﾀｰ_2.仕入先CD "
	xSql = xSql & "   AND G_物流ｾﾝﾀｰ在庫入力F_2.物流ｾﾝﾀｰCD = M_物流ｾﾝﾀｰ_2.物流ｾﾝﾀｰCD "
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       G_物流ｾﾝﾀｰ移動入力F AS G_物流ｾﾝﾀｰ移動入力F_移動先 "
	xSql = xSql & "    ON G_物流ｾﾝﾀｰ在庫入力F.ID = G_物流ｾﾝﾀｰ移動入力F_移動先.移動先ID"
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       (SELECT *"
	xSql = xSql & "          FROM G_物流ｾﾝﾀｰ在庫入力F"
	If (cint(agintComType) = cint(CON_SIIRE)) Then
		'仕入先ログイン時
		xSql = xSql & "         WHERE G_物流ｾﾝﾀｰ在庫入力F.物流ｾﾝﾀｰ仕入先CD =" & aglngKigyoCd
		xSql = xSql & "	          AND G_物流ｾﾝﾀｰ在庫入力F.企業CD IN(SELECT DISTINCT 企業CD FROM M_物流ｾﾝﾀｰ営業所店舗関連 WHERE 仕入先CD =" & aglngKigyoCd & ") "
	Else
		'企業ログイン時
		If aglngKigyoCd = P_CON_BUTSURYU_KIGYO_CODE Then
			xSql = xSql & "         WHERE G_物流ｾﾝﾀｰ在庫入力F.物流ｾﾝﾀｰ仕入先CD IN(SELECT DISTINCT 仕入先CD FROM M_物流ｾﾝﾀｰ営業所店舗関連 WHERE 企業CD IN (SELECT DISTINCT 新企業CD "
			xSql = xSql & "                                                                                                                                 FROM MNT_物流ｾﾝﾀｰ利用企業CD切替 WITH(NOLOCK) "
			xSql = xSql & "                                                                                                                              ) "
			xSql = xSql & "                                                      ) "
		Else
			xSql = xSql & "         WHERE G_物流ｾﾝﾀｰ在庫入力F.物流ｾﾝﾀｰ仕入先CD IN(SELECT DISTINCT 仕入先CD FROM M_物流ｾﾝﾀｰ営業所店舗関連 WHERE 企業CD =" & aglngKigyoCd & ")"
		End If
		xSql = xSql & "	          AND G_物流ｾﾝﾀｰ在庫入力F.企業CD =" & aglngKigyoCd
	End If
	xSql = xSql & "	          AND G_物流ｾﾝﾀｰ在庫入力F.入力区分 = '4'"
	xSql = xSql & "	          AND G_物流ｾﾝﾀｰ在庫入力F.入出庫区分 = '1'"
	xSql = xSql & "	          AND G_物流ｾﾝﾀｰ在庫入力F.数量 IS NOT NULL "
	xSql = xSql & "	          AND G_物流ｾﾝﾀｰ在庫入力F.物流ｾﾝﾀｰCD <> '" & aglngButsuCd & "' "
	xSql = xSql & "       ) AS G_物流ｾﾝﾀｰ在庫入力F_3 "
	xSql = xSql & "    ON G_物流ｾﾝﾀｰ在庫入力F_3.ID = G_物流ｾﾝﾀｰ移動入力F_移動先.移動元ID "
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       M_物流ｾﾝﾀｰ AS M_物流ｾﾝﾀｰ_3 "
	xSql = xSql & "    ON G_物流ｾﾝﾀｰ在庫入力F_3.物流ｾﾝﾀｰ仕入先CD = M_物流ｾﾝﾀｰ_3.仕入先CD "
	xSql = xSql & "   AND G_物流ｾﾝﾀｰ在庫入力F_3.物流ｾﾝﾀｰCD = M_物流ｾﾝﾀｰ_3.物流ｾﾝﾀｰCD "
	If aglngToriShiwakeCd <> "NOSELECT" Then
		xSql = xSql & " INNER JOIN"
		xSql = xSql & "       (SELECT 食材CD"
		xSql = xSql & "          FROM M_仕分ｸﾞﾙｰﾌﾟ設定_物流ｾﾝﾀｰ在庫"
		xSql = xSql & "         WHERE 物流ｾﾝﾀｰ仕入先CD = " & aglngToriShiireCd
		xSql = xSql & "           AND 物流ｾﾝﾀｰCD = " & agstrToriButsuCd
		xSql = xSql & "           AND 仕分ｸﾞﾙｰﾌﾟCD = " & aglngToriShiwakeCd
		xSql = xSql & "       ) WK_仕分ｸﾞﾙｰﾌﾟ"
		xSql = xSql & "    ON G_物流ｾﾝﾀｰ在庫入力F.企業食材CD = WK_仕分ｸﾞﾙｰﾌﾟ.食材CD"
	End If
	xSql = xSql & " WHERE G_物流ｾﾝﾀｰ在庫入力F.物流ｾﾝﾀｰCD =" & aglngButsuCd
	If (cint(agintComType) = cint(CON_SIIRE)) Then
		'仕入先ログイン時
		xSql = xSql & "   AND G_物流ｾﾝﾀｰ在庫入力F.物流ｾﾝﾀｰ仕入先CD =" & aglngKigyoCd
		xSql = xSql & "   AND G_物流ｾﾝﾀｰ在庫入力F.企業CD IN(SELECT DISTINCT 企業CD FROM M_物流ｾﾝﾀｰ営業所店舗関連 WHERE 仕入先CD =" & aglngKigyoCd & ")"
		IF (agstrFoodCdFrom <> "") Then
			'食材CD_FROM入力時
			xSql = xSql & "   AND M_業者企業食材.業者食材CD >= '" & agstrFoodCdFrom & "'"
		End If
		IF (agstrFoodTo <> "") Then
			'食材CD_TO入力時
			xSql = xSql & "   AND M_業者企業食材.業者食材CD <= '" & agstrFoodTo & "'"
		End If
		IF (agstrFoodName <> "") Then
			'食材名称入力時
			xSql = xSql & "   AND M_業者企業食材.業者食材名称 LIKE '%"& agstrFoodName &"%'"
		End If
	Else
		'企業ログイン時
		If aglngKigyoCd = P_CON_BUTSURYU_KIGYO_CODE Then
			xSql = xSql & "   AND G_物流ｾﾝﾀｰ在庫入力F.物流ｾﾝﾀｰ仕入先CD IN(SELECT DISTINCT 仕入先CD FROM M_物流ｾﾝﾀｰ営業所店舗関連 WHERE 企業CD IN (SELECT DISTINCT 新企業CD "
			xSql = xSql & "                                                                                                                         FROM MNT_物流ｾﾝﾀｰ利用企業CD切替 WITH(NOLOCK) "
			xSql = xSql & "                                                                                                                      ) "
			xSql = xSql & "                                              ) "
		Else
			xSql = xSql & "   AND G_物流ｾﾝﾀｰ在庫入力F.物流ｾﾝﾀｰ仕入先CD IN(SELECT DISTINCT 仕入先CD FROM M_物流ｾﾝﾀｰ営業所店舗関連 WHERE 企業CD =" & aglngKigyoCd & ")"
		End If
		xSql = xSql & "   AND G_物流ｾﾝﾀｰ在庫入力F.企業CD =" & aglngKigyoCd
		If (agstrFoodCdFrom <> "") Then
			'食材CD_FROM入力時
			xSql = xSql & "   AND M_業者企業食材.企業食材CD >= '" & agstrFoodCdFrom & "'"
		End If
		If (agstrFoodTo <> "") Then
			'食材CD_TO入力時
			xSql = xSql & "   AND M_業者企業食材.企業食材CD <= '" & agstrFoodTo & "'"
		End If
		If (agstrFoodName <> "") Then
			'食材名称入力時
			xSql = xSql & "   AND M_業者企業食材.企業食材名称 LIKE '%"& agstrFoodName &"%'"
		End If
	End If
	
	If agstrTaisyoYMFlg = "0" Then
		xSql = xSql & "   AND G_物流ｾﾝﾀｰ在庫入力F.対象年月日 = '" & agstrTaisyoYMD & "' "
	Else
		xSql = xSql & "   AND SUBSTRING(G_物流ｾﾝﾀｰ在庫入力F.対象年月日,1,7) = '" & agstrTaisyoYM & "' "
	End If
	If agintNyuryoku = 1 Or agintNyuryoku = 4 Then 
	'実在庫、移動の場合は入力区分のみで絞り込む
		xSql = xSql & "	  AND G_物流ｾﾝﾀｰ在庫入力F.入力区分 = " & agintNyuryoku
	ElseIf agintNyuryoku = 2 Or agintNyuryoku = 3 Then
		'入庫、出庫の場合は入力区分、入出庫区分で絞り込む
		xSql = xSql & "	  AND G_物流ｾﾝﾀｰ在庫入力F.入力区分 = " & agintNyuryoku
		if (agstrNyusyukko <> "NOSELECT") Then
		'入出庫区分が選択なしの場合は絞り込まない
			xSql = xSql & "	  AND G_物流ｾﾝﾀｰ在庫入力F.入出庫区分 = " & agstrNyusyukko
		End If
	End If
	If (agstrDaibunruiCd <> "NOSELECT") Then
		'大分類CD選択時
		xSql = xSql & "   AND M_企業食材.大分類CD = " & agstrDaibunruiCd
	End If
	If (cint(agintComType) <> cint(CON_SIIRE) And aglngShiireCd <> "NOSELECT") Then
		'仕入先以外ログイン時
		If (agintShiireKbn = 0) Then
			'仕入先区分 = 0
			xSql = xSql & "   AND G_物流ｾﾝﾀｰ在庫入力F.仕入先CD = " & aglngShiireCd
		ElseIf (agintShiireKbn = 1) Then
			'仕入先区分 = 1（小口仕入先）
			xSql = xSql & "   AND G_物流ｾﾝﾀｰ在庫入力F.小口仕入先CD = " & aglngShiireCd
		End If
	End If
	If (agstrLocEigyoCd <> "NOSELECT") Then
		'ﾛｹｰｼｮﾝ選択時の場合
		xSql = xSql & "   AND M_業者企業食材.業者食材CD IN(SELECT 業者食材CD FROM M_ﾛｹｰｼｮﾝ設定 WHERE 仕入先CD =" & aglngButsuShiireCd & " AND 営業所CD =" & agstrLocEigyoCd & ") "
	End If
	xSql = xSql & "   AND G_物流ｾﾝﾀｰ在庫入力F.数量 IS NOT NULL "
	xSql = xSql & " ORDER BY"
	xSql = xSql & "       G_物流ｾﾝﾀｰ在庫入力F.物流ｾﾝﾀｰ仕入先CD"
	xSql = xSql & "     , G_物流ｾﾝﾀｰ在庫入力F.対象年月日"
	xSql = xSql & "     , G_物流ｾﾝﾀｰ在庫入力F.企業食材CD"
	xSql = xSql & "     , G_物流ｾﾝﾀｰ在庫入力F.入力区分"
	xSql = xSql & "     , G_物流ｾﾝﾀｰ在庫入力F.入出庫区分"
	'SQL実行
	Select Case cfMkArraySearchData(xSql, xCnt, xDlData, False)
		Case SQL_NG
			Call csOutputLogTxt(err.number, "asSet_DownLoadFile(meisai.asp):" & err.Description & "【SQL】:" & xSql, "Error", "ggf370")
			apintError = SQL_NG
			Exit Function
		Case SQL_DATA_NONE,SQL_DATA_DEL 
			apintError = SQL_DATA_NONE
			Exit Function
	End Select	
   

    'ﾀﾞｳﾝﾛｰﾄﾞ
    Response.Expires = 0
    Response.Buffer = true
    Response.Clear
	Response.AddHeader "Content-Disposition","filename=zaikonyuryoku.csv"
	Response.AddHeader "Content-Type", "text/csv; charset=iso-8859-1"
	Response.ContentType = "application/x-download"
	
	'ﾃﾞｰﾀｸﾘｱ
	xCsv = ""
	'ﾍｯﾀﾞｰｾｯﾄ
    xCsv = xHed & VbNewLine
	

	'ｶｳﾝﾀ初期化
    for xRow=0 to ubound(xDlData,2)
		for xCol = 0 to ubound(xDlData)+1
			select case xCol
			case 0,2,4,5,6,7,8,10,12,14,17
				'対象年月、物流ｾﾝﾀｰ仕入先名、物流ｾﾝﾀｰ名、日付、食材ｺｰﾄﾞ、食材名称、規格、入力区分名、入出庫区分名、移動先(元)物流ｾﾝﾀｰ名、単位
				xCsv = xCsv & """" & xDlData(xCol,xRow) & ""","
			case 18
				'メモ
				xCsv = xCsv & """" & xDlData(xCol,xRow) & """"
			case else
				xCsv = xCsv & xDlData(xCol,xRow) & ","
			end select
        next
        xCsv = xCsv & VbNewLine
	    Response.Write xCsv
	    Response.flush
		xCsv=""
    next
    
    Response.end
    
    '正常終了
	asSet_DownLoadFile = True

End Function
%>

<%
Function afReportHTML()
'************************************************************************
'*  関数名　　: Function afReportHTML() 
'*  機能概要　: 帳票表示HTMLの作成
'*  引数　　　: 無し
'*  戻り値　　: True:成功 False:失敗
'*  備考　　　:
'*  更新履歴　: Rev 11.3.31 新規作成  by 宮本
'************************************************************************
	Dim xSql
	Dim xobjSvf		'帳票エンジン
		
'On Error Resume Next

	afReportHTML = False

'☆☆☆　Satus表示　☆☆☆☆
		call csSetPGSTATUS_Bar(1)
'☆☆☆　Satus表示　☆☆☆☆
	
	'帳票データ抽出用SQL
	xSql = ""
	xSql = xSql & "SELECT"
	xSql = xSql & "  SVG_物流ｾﾝﾀｰ在庫入力.*"
	xSql = xSql & " ,M_仕入先.仕入先名称 AS 物流ｾﾝﾀｰ仕入先名"
	xSql = xSql & " ,(CASE WHEN SVG_物流ｾﾝﾀｰ在庫入力.規格 = '' THEN SVG_物流ｾﾝﾀｰ在庫入力.食材名称 ELSE SVG_物流ｾﾝﾀｰ在庫入力.食材名称 + '【' + SVG_物流ｾﾝﾀｰ在庫入力.規格 + '】' END) AS 食材名称規格"
	xSql = xSql & " , RIGHT('0000000' + CONVERT(Varchar,SVG_物流ｾﾝﾀｰ在庫入力.対象年月), 7)"
	xSql = xSql & "   + RIGHT('00000000' + CONVERT(Varchar,SVG_物流ｾﾝﾀｰ在庫入力.物流ｾﾝﾀｰ仕入先CD), 8)"
	xSql = xSql & "   + RIGHT('0000' + CONVERT(Varchar,SVG_物流ｾﾝﾀｰ在庫入力.物流ｾﾝﾀｰCD), 4) AS 改ページキー"
	xSql = xSql & " , 日付 + '/' + 食材CD + CONVERT(VARCHAR,入力区分CD) + CONVERT(VARCHAR,入出庫区分CD) AS サプレス1"
	xSql = xSql & " , 日付 + '/' + 食材CD + CONVERT(VARCHAR,入力区分CD) + CONVERT(VARCHAR,入出庫区分CD) AS サプレス2"
	xSql = xSql & " , 日付 + '/' + 食材CD + CONVERT(VARCHAR,入力区分CD) + CONVERT(VARCHAR,入出庫区分CD) AS サプレス3"
	xSql = xSql & " , 日付 + '/' + 食材CD + CONVERT(VARCHAR,入力区分CD) + CONVERT(VARCHAR,入出庫区分CD) AS サプレス4"
	xSql = xSql & " , 日付 + '/' + 食材CD + CONVERT(VARCHAR,入力区分CD) + CONVERT(VARCHAR,入出庫区分CD) AS サプレス5"
	xSql = xSql & " FROM SVG_物流ｾﾝﾀｰ在庫入力"
	xSql = xSql & " INNER JOIN M_仕入先"
	xSql = xSql & "  ON SVG_物流ｾﾝﾀｰ在庫入力.物流ｾﾝﾀｰ仕入先CD = M_仕入先.仕入先CD"
	xSql = xSql & " WHERE SESSIONID = '" & agstrSessionID & "'"
	xSql = xSql & "  AND 作成日時 = '" & apstrSysDate & "'"
	xSql = xSql & "  AND 数量 IS NOT NULL"
	xSql = xSql & " ORDER BY"
	xSql = xSql & "  SVG_物流ｾﾝﾀｰ在庫入力.対象年月"
	xSql = xSql & " ,SVG_物流ｾﾝﾀｰ在庫入力.物流ｾﾝﾀｰ仕入先CD"
	xSql = xSql & " ,SVG_物流ｾﾝﾀｰ在庫入力.物流ｾﾝﾀｰCD"
	xSql = xSql & " ,CONVERT(int,SVG_物流ｾﾝﾀｰ在庫入力.日付)"
	xSql = xSql & " ,SVG_物流ｾﾝﾀｰ在庫入力.食材CD"
	xSql = xSql & " ,SVG_物流ｾﾝﾀｰ在庫入力.入力区分CD"
	xSql = xSql & " ,SVG_物流ｾﾝﾀｰ在庫入力.入出庫区分CD"
	xSql = xSql & " ,SVG_物流ｾﾝﾀｰ在庫入力.移動物流ｾﾝﾀｰCD"
	
	'帳票データの存在チェック
	Select Case csIsReportDataExist(xSql, False)
		case SQL_DATA_NONE,SQL_DATA_DEL
			apintError = SQL_DATA_NONE
			exit Function
		case SQL_NG
			apintError = SQL_NG
			exit Function
	End Select
	
	'帳票エンジンのオブジェクト生成
	Set xobjSvf = New SvfAccessor
	
	'レイアウトファイル名
	xobjSvf.pLayoutFileName = "ggf370.xml"
	'データ抽出SQL
	xobjSvf.pSql = xSql
	'出力形式(ページ,日付,時間)
	xobjSvf.SetFormat Request("hidPage"), Request("hidDate"), Request("hidTime")
	
	'帳票出力処理実行
	fName = xobjSvf.Execute()
	bRunSuccess = (fName <> "")
	iWhichRpt = CInt(Request.QueryString("cboReport"))
	
	'オブジェクトの破棄
	Set xobjSvf = Nothing
	
	'操作監視履歴(検索終了)
	If (bRunSuccess And PG_KANSHI="ON") Then
		Call cfSrchWriteEndLog(false, apstrOutputDate)
	End If
	
'☆☆☆　Satus表示　☆☆☆☆
	Call csSetPGSTATUS_F()
	Call csClsPGSTATUS()
'☆☆☆　Satus表示　☆☆☆☆

%>
<script language="javascript">
<!--
	ajPrevOn_Cyohyo();
//-->
</script>
<%
	
	'帳票表示HTMLの生成
	If bRunSuccess Then
		Call SendActiveXHTML_PDF(False, "parent.fraCommand.afPreview(2);")
	Else
		Call SendRunReportError()
	End If
	Call CloseAndCleanup()

	afReportHTML = True
	
End Function
%>

<%
Sub asEditHTML()
'************************************************************************
'*  関数名　　: Sub asEditHTML() 
'*  機能概要　: 明細表示HTML文作成
'*  引数　　　: 無し
'*  備考　　　:
'*  更新履歴　: Rev 11.3.31 新規作成  by 宮本
'************************************************************************
	Dim apblnNextBtn	'ﾎﾞﾀﾝ制御用
	Dim apblnBackBtn	'ﾎﾞﾀﾝ制御用
	Dim xIdx			'一時INDEX
	Dim apintIdx
	Dim xResult	

	If agintNyuryoku <> 4 Then
		'入力区分が移動以外の場合
		Call asPreKensaku
		xResult = agblnResultFlg
	Else
		'入力区分が移動の場合
		Call asPreKensakuIdou
		xResult = apintError
	End If
	'エラーチェック
	Select Case xResult
		Case SQL_DATA_NONE,SQL_DATA_DEL
			apintError = SQL_DATA_NONE
			Call asErrorHTML_DATA()
			Exit Sub
		Case SQL_NG
			apintError = SQL_NG
			Call asErrorHTML_DATA()
			Exit Sub
	End Select
	
	'件数保持
	agRecCnt=ubound(agstrTblData,2)

'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_F()
	call csClsPGSTATUS()
'☆☆☆　Satus表示　☆☆☆☆

%>
<script language="JavaScript">
<!--
<%
	call csFuncIsCode
%>
function afChkUpd()
{
<% 
	For xIdx = 0 to agRecCnt
%>
	if (document.frmMeisai.hidSuryo<%=xIdx%>.value != "") {
		//--- 正数チェック
		if (document.frmMeisai.hidSuryo<%=xIdx%>.value < 0) {
			alert("正数を入力してください");
			frmMeisai.hidSuryo<%=xIdx%>.focus();
			return false;				
		}
		//--- 桁数チェック（整数4桁、小数3桁）
		<% csIsNumeric2 "frmMeisai.hidSuryo" & xIdx, 4, 3 %>
	}
<%	//実在庫の場合
	if agintNyuryoku = 1 then
%>
		if (document.frmMeisai.hidSuryo<%=xIdx%>.value == "") {
			//--- 必須チェック
			if (document.frmMeisai.txtSuryo<%=xIdx%>.value != "") {
				alert("実在庫は0以上を入力してください");
				frmMeisai.hidSuryo<%=xIdx%>.focus();
				return false;				
			}
		}
<% 
	end if
%>
	if (document.frmMeisai.hidMemo<%=xIdx%>.value != "") {
		//メモカンマチェック
		if (frmMeisai.hidMemo<%=xIdx%>.value.search(",") > -1) {
			alert("不正な文字が使用されています");
			frmMeisai.hidMemo<%=xIdx%>.focus();
			return false;
		}
		//メモByteチェック
		<% csChkLength "frmMeisai.hidMemo" & xIdx, 50 %>
		//メモSqlチェック
		<% csChkSQL "frmMeisai.hidMemo" & xIdx %>
	}
<% 
	Next
%>	
	return true;
}
	
//-->
</script>
	
<body onload="CommandRedrawOK();">

<center>
<form action="meisai.asp" method="post" name="frmMeisai" target="fraMeisai" onsubmit="return false">
	
	<%If agintNyuryoku <> 4 Then%>
	<!--ボタン・件数部-->
	<table ALIGN="center" BORDER="0" CELLSPACING="0" CELLPADDING="0" width="770">
	<tr>
		<td width="20%" align="center">
			<table BORDER="0" CELLSPACING="1" CELLPADDING="1">
			<tr>
				<td NOWRAP align="right" height="15px" valign="middle" width="20%" colspan="6" >
				<input type="button" value="更新" name="btnUpdate" style="width:100px; HEIGHT:25px; background-color:#FF82AB; color:#363636; font-weight:bold; font-size=14;" onclick="if(afChkUpd()){if(afUpdateMsg()){parent.fraCommand.afFrmInfo(1);}}">
			</tr>
			<tr>
				<%select case agblnResultFlg%>
				<%case BUTTON_NONE	'初回検索時,残りデータ無しの処理%>	
				<TD width=25%>　
					<LABEL style="WIDTH: 75px" width=75>
					</LABEL>			
				</TD>
				<%case BUTTON_BACK	'最後のページのときの処理%>
				<TD  width=25% align=right>　
					<INPUT type="button" value="前のデータ" name=btnBefore style="WIDTH: 75px" width=75 
					onclick="frmMeisai.hidKensakuHoukou.value=2;if(afChkUpd()){afBackNext();}">

				</TD>
				<%case BUTTON_BOTH	'途中のページのときの処理%>
				<TD  width=25% align=right>　
					<INPUT type="button" value="前のデータ" name=btnBefore style="WIDTH: 75px" width=75 
					onclick="frmMeisai.hidKensakuHoukou.value=2;if(afChkUpd()){afBackNext();}">

				</TD>
				<%case BUTTON_NEXT	'最初のページのときの処理%>
				<TD width=25% align=right>　
					<LABEL style="WIDTH: 75px" width=75>
					</LABEL>
				</TD>
				<%end select%>

				<TD width=50% align=center>
					<TABLE width=200 BORDER="1" CELLSPACING="0" CELLPADDING="0"
						   bordercolor		=<% = GG_TABLE_BORDERCOLOR %> 
						   bordercolordark	=<% = GG_TABLE_BORDERCOLORDARK %> 
						   bordercolorlight	=<% = GG_TABLE_BORDERCOLORLIGHT %>>
							<TR>		
							<TD NOWRAP ALIGN="center" bgcolor=<% = GG_TABLE_TITLE %> height=21px>
								<FONT color=white>件数：</FONT>
								<FONT color=white><STRONG><% = aglngTotalData %></STRONG></FONT>
								<FONT color=white>件</font>
								<select name="selPage" onChange="if(afChkUpd()){afMovePage(<%=agintHyoujiKensu%>,this.value);}else{this.value=<%= agintRcdNum/agintHyoujiKensu+1%>;}">
							<%	For apintIdx = 1 To CLng((CLng(aglngTotalData) + agintHyoujiKensu - 1) \ agintHyoujiKensu) 
									If apintIdx = CLng(agintRcdNum / agintHyoujiKensu + 1) Then	
							%>			<option value="<%=apintIdx%>" selected><%=apintIdx%></option>
							<%		Else %>
										<option value="<%=apintIdx%>"><%=apintIdx%></option>
							<%		End If %>
							<%	Next %>
								</select>
								<FONT color=white>
								（<% = agintRcdNum/agintHyoujiKensu+1%> / <% = (Clng(aglngTotalData)+agintHyoujiKensu-1)\agintHyoujiKensu %>ページ）
								</FONT>
							</TD>
							</TR>	
					</TABLE>	
				</TD>
				<TD width=25% align=left>
						
				<%if (agblnResultFlg = BUTTON_BOTH) or (agblnResultFlg = BUTTON_NEXT) then%>
					<INPUT type="button" value="次のデータ" name=btnAfter style="WIDTH: 75px" width=75 
					onclick="frmMeisai.hidKensakuHoukou.value=1;if(afChkUpd()){afBackNext();}">
					</TD>
				<%else%>
					</TD>
				<%end if%>
				<TD width=25% align=left>
					<input type="button" value="入力リセット" name="btnReset" onclick="reset();">					
				</TD>
			</tr>
			</table>
					
		</td>
	</tr>
	</table>
<%
		'検索結果データ表示
		Select Case agintNyuryoku
			Case 1	'実在庫
				Call asKekkaTbl_JitsuZaiko						
			Case 2	'入庫
				Call asKekkaTbl_Nyuko	
			Case 3	'出庫
				Call asKekkaTbl_Syukko	
		End Select
	Else 
		'移動の時は専用の件数処理を行う
		'移動
		Call asKekkaTbl_Idou	
	End If 
		
	Call asEditHTML_hidden
%>
</body>
</html>
<%
End Sub
%>

<%
Sub asKekkaTbl_JitsuZaiko()
'************************************************************************
'*  関数名　　: Sub asKekkaTbl() 
'*  機能概要　: 検索結果のテーブルHTML文作成（実在庫）
'*  引数　　　: 無し
'*  備考　　　:
'*  更新履歴　: Rev 11.3.31 新規作成  by 宮本
'************************************************************************
	Dim xIdx
	DIm apstrColor
	DIm apstrShiiresakiCd
	DIm apstrKoguchiShiiresakiCd
	DIm apstrShiiresakiNm
	
	'ダミー仕入先CD格納
	apstrShiiresakiCd = -1
	'ダミー小口仕入先CD格納
	apstrKoguchiShiiresakiCd = -1
%>
	<table WIDTH="1000px" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor=<% = GG_TABLE_BORDERCOLOR %> bordercolordark=<% = GG_TABLE_BORDERCOLORDARK %> bordercolorlight=<% = GG_TABLE_BORDERCOLORLIGHT %>>
	<%'ヘッダ部%>
	<tr height="15px">
		<td noWrap width="100px" bgcolor=<% = GG_TABLE_TITLE %> ALIGN="center"><font color="white">食材コード</font></td>
		<td noWrap width="333px" bgcolor=<% = GG_TABLE_TITLE %> ALIGN="center"><font color="white">食材名</font></td>
		<td noWrap width="142px" bgcolor=<% = GG_TABLE_TITLE %> ALIGN="center"><font color="white">規格</font></td>
		<td noWrap width="60px" bgcolor=<% = GG_TABLE_TITLE %> ALIGN="center"><font color="white">単位</font></td>
		<td noWrap width="85px" bgcolor=<% = GG_TABLE_TITLE %> ALIGN="center"><font color="white">理論在庫</font></td>
		<td noWrap width="85px" bgcolor=<% = GG_TABLE_TITLE %> ALIGN="center"><font color="white">実在庫</font></td>
		<td noWrap width="200px" bgcolor=<% = GG_TABLE_TITLE %> ALIGN="center"><font color="white">メモ</font></td>
	</tr>
	<%'明細部%>
	<%For xIdx = 0 To agRecCnt%>
	<%
	'仕入先ヘッダ出力判断
	If agintOrder = 1 Then
		If CLng(agstrTblData(6,xIdx)) <> CLng(apstrShiiresakiCd) Or CLng(agstrTblData(7,xIdx)) <> CLng(apstrKoguchiShiiresakiCd) Then
			apstrShiiresakiCd = agstrTblData(6,xIdx)
			apstrKoguchiShiiresakiCd = agstrTblData(7,xIdx)
			apstrShiiresakiNm = agstrTblData(8,xIdx)
		%>
	
	<%if clng(agstrTblData(6,xIdx)) = 0 And clng(agstrTblData(7,xIdx)) = 0 then	'仕入先CD=0で小口仕入先がNULL(0)の場合は「設定なし」%>
	<tr height="15px">
		<td noWrap width="1000px" bgcolor=<% = GG_TABLE_TITLE %> ALIGN="left" colspan="7"><font color="white">仕入先：小口仕入先設定なし</font></td>
	</tr>
	<%elseif clng(apstrKoguchiShiiresakiCd) <> 0 then '小口仕入先を設定%>
	<tr height="15px">
		<td noWrap width="1000px" bgcolor=<% = GG_TABLE_TITLE %> ALIGN="left" colspan="7"><font color="white">仕入先：（<%= apstrKoguchiShiiresakiCd %>）<%= apstrShiiresakiNm %></font></td>
	</tr>
	<%elseif clng(apstrShiiresakiCd) <> 0 then '仕入先を設定%>
	<tr height="15px">
		<td noWrap width="1000px" bgcolor=<% = GG_TABLE_TITLE %> ALIGN="left" colspan="7"><font color="white">仕入先：（<%= apstrShiiresakiCd %>）<%= apstrShiiresakiNm %></font></td>
	</tr>
	<%end if%>
	
		<%
		End If
	End If
	%>
	<tr height="15px" >
		<td noWrap width="100px" bgcolor=<% = GG_TABLE_FIELD %> ALIGN="right"><%= cfSetSpace(agstrTblData(12,xIdx)) %></td>
		<td noWrap width="333px" bgcolor=<% = GG_TABLE_FIELD %> ALIGN="left"><%= cfSetSpace(agstrTblData(13,xIdx)) %></td>
		<td noWrap width="142px" bgcolor=<% = GG_TABLE_FIELD %> ALIGN="left"><%= cfSetSpace(agstrTblData(14,xIdx)) %></td>
		<td noWrap width="60px" bgcolor=<% = GG_TABLE_FIELD %> ALIGN="center"><%= cfSetSpace(agstrTblData(15,xIdx))%></td>
		<%if not isnull(agstrTblData(16,xIdx)) then %>
		<td noWrap width="85px" bgcolor=<% = GG_TABLE_FIELD %> ALIGN="right"><%= FormatNumber(agstrTblData(16,xIdx),3,-1,0,-1) %></td>
		<%else %>
		<td noWrap width="85px" bgcolor=<% = GG_TABLE_FIELD %> ALIGN="right"><%= cfSetSpace(agstrTblData(16,xIdx)) %></td>
		<%end if %>
		<%if not isnull(agstrTblData(17,xIdx)) then %>
		<td noWrap width="85px" bgcolor=<% = GG_TABLE_FIELD %> ALIGN="right">
			<input name="hidSuryo<%=xIdx%>" value="<% = FormatNumber(agstrTblData(17,xIdx),3,-1,0,0) %>" style="text-align:right; HEIGHT:22px; WIDTH:85px; ime-mode:disabled;" maxlength="8">
		</td>
		<%else %>
		<td noWrap width="85px" bgcolor=<% = GG_TABLE_FIELD %> ALIGN="right">
			<input name="hidSuryo<%=xIdx%>" value="<% = agstrTblData(17,xIdx) %>" style="text-align:right; HEIGHT:22px; WIDTH:85px; ime-mode:disabled;" maxlength="8">
		</td>
		<%end if %>
		<input type="hidden" name="txtSuryo<%=xIdx%>" value="<% = agstrTblData(22,xIdx) %>">
		<td noWrap width="200px" bgcolor=<% = GG_TABLE_FIELD %> ALIGN="left">
			<input name="hidMemo<%=xIdx%>" value="<% = agstrTblData(25,xIdx) %>" style="text-align:left; HEIGHT: 22px; WIDTH:200px;" maxlength="50">
		</td>
		<input type="hidden" name="txtID<%=xIdx%>" value="<% = agstrTblData(2,xIdx) %>">
	</tr>
	<%Next%>
	</table>
<%
End Sub
%>

<%
Sub asKekkaTbl_Nyuko()
'************************************************************************
'*  関数名　　: Sub asKekkaTbl_Nyuko() 
'*  機能概要　: 検索結果のテーブルHTML文作成（入庫）
'*  引数　　　: 無し
'*  備考　　　:
'*  更新履歴　: Rev 11.3.31 新規作成  by 宮本
'************************************************************************
	Dim xIdx
	DIm apstrColor
	DIm apstrShiiresakiCd
	DIm apstrKoguchiShiiresakiCd
	DIm apstrShiiresakiNm
	
	'ダミー仕入先CD格納
	apstrShiiresakiCd = -1
	'ダミー小口仕入先CD格納
	apstrKoguchiShiiresakiCd = -1
%>

	<table WIDTH="1000px" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor=<% = GG_TABLE_BORDERCOLOR %> bordercolordark=<% = GG_TABLE_BORDERCOLORDARK %> bordercolorlight=<% = GG_TABLE_BORDERCOLORLIGHT %>>
	<%'ヘッダ部%>
	<tr height="15px">
		<td noWrap width="100px" bgcolor=<% = GG_TABLE_TITLE %> ALIGN="center"><font color="white">食材コード</font></td>
		<td noWrap width="333px" bgcolor=<% = GG_TABLE_TITLE %> ALIGN="center"><font color="white">食材名</font></td>
		<td noWrap width="142px" bgcolor=<% = GG_TABLE_TITLE %> ALIGN="center"><font color="white">規格</font></td>
		<td noWrap width="60px" bgcolor=<% = GG_TABLE_TITLE %> ALIGN="center"><font color="white">単位</font></td>
		<td noWrap width="85px" bgcolor=<% = GG_TABLE_TITLE %> ALIGN="center"><font color="white">入庫数</font></td>
		<td noWrap width="285px" bgcolor=<% = GG_TABLE_TITLE %> ALIGN="center" colspan="2"><font color="white">メモ</font></td>
	</tr>
	<%'明細部%>
	<%For xIdx = 0 to agRecCnt%>
	<%
	'仕入先ヘッダ出力判断
	If agintOrder = 1 Then
		If CLng(agstrTblData(6,xIdx)) <> CLng(apstrShiiresakiCd) Or CLng(agstrTblData(7,xIdx)) <> CLng(apstrKoguchiShiiresakiCd) Then	'仕入先あるいは小口仕入先が変わったか？
			apstrShiiresakiCd = agstrTblData(6,xIdx)
			apstrKoguchiShiiresakiCd = agstrTblData(7,xIdx)
			apstrShiiresakiNm = agstrTblData(8,xIdx)
		%>
				
	<%If CLng(agstrTblData(6,xIdx)) = 0 And CLng(agstrTblData(7,xIdx)) = 0 Then '仕入先CD=0で小口仕入先がNULLの場合は「設定なし」%>
	<tr height="15px">
		<td noWrap width="1000px" bgcolor=<% = GG_TABLE_TITLE %> ALIGN="left" colspan="7"><font color="white">仕入先：小口仕入先設定なし</font></td>
	</tr>
	<%ElseIf CLng(apstrKoguchiShiiresakiCd) <> 0 Then '小口仕入先を設定%>
	<tr height="15px">
		<td noWrap width="1000px" bgcolor=<% = GG_TABLE_TITLE %> ALIGN="left" colspan="7"><font color="white">仕入先：（<%= apstrKoguchiShiiresakiCd %>）<%= apstrShiiresakiNm %></font></td>
	</tr>
	<%ElseIf CLng(apstrShiiresakiCd) <> 0 Then '仕入先を設定%>
	<tr height="15px">
		<td noWrap width="1000px" bgcolor=<% = GG_TABLE_TITLE %> ALIGN="left" colspan="7"><font color="white">仕入先：（<%= apstrShiiresakiCd %>）<%= apstrShiiresakiNm %></font></td>
	</tr>
	<%End If%>
	
		<%
		End If
	End If	
	%>
	<tr height="15px" >
		<td noWrap width="100px" bgcolor=<% = GG_TABLE_FIELD %> ALIGN="right"><%= cfSetSpace(agstrTblData(12,xIdx)) %></td>
		<td noWrap width="333px" bgcolor=<% = GG_TABLE_FIELD %> ALIGN="left"><%= cfSetSpace(agstrTblData(13,xIdx)) %></td>
		<td noWrap width="142px" bgcolor=<% = GG_TABLE_FIELD %> ALIGN="left"><%= cfSetSpace(agstrTblData(14,xIdx)) %></td>
		<td noWrap width="60px" bgcolor=<% = GG_TABLE_FIELD %> ALIGN="center"><%= cfSetSpace(agstrTblData(15,xIdx))%></td>
		<%if not isnull(agstrTblData(17,xIdx)) then %>
		<td noWrap width="85px" bgcolor=<% = GG_TABLE_FIELD %> ALIGN="right">
			<input name="hidSuryo<%=xIdx%>" value="<% = FormatNumber(agstrTblData(17,xIdx),3,-1,0,0) %>" style="text-align:right; HEIGHT:22px; WIDTH:85px; ime-mode:disabled;" maxlength="8">
		</td>
		<%else %>
		<td noWrap width="85px" bgcolor=<% = GG_TABLE_FIELD %> ALIGN="right">
			<input name="hidSuryo<%=xIdx%>" value="<% = agstrTblData(17,xIdx) %>" style="text-align:right; HEIGHT:22px; WIDTH:85px; ime-mode:disabled;" maxlength="8">
		</td>
		<%end if %>
		<input type="hidden" name="txtSuryo<%=xIdx%>" value="<% = agstrTblData(17,xIdx) %>">
		<td noWrap width="285px" bgcolor=<% = GG_TABLE_FIELD %> ALIGN="left" colspan="2">
			<input name="hidMemo<%=xIdx%>" value="<% = agstrTblData(25,xIdx) %>" style="text-align:left; HEIGHT:22px; WIDTH:285px;" maxlength="50">
		</td>
		<input type="hidden" name="txtID<%=xIdx%>" value="<% = agstrTblData(2,xIdx) %>">
	</tr>
	<%Next%>
	</table>
<%
End Sub
%>

<%
Sub asKekkaTbl_Syukko()
'************************************************************************
'*  関数名　　: Sub asKekkaTbl_Syukko() 
'*  機能概要　: 検索結果のテーブルHTML文作成（出庫）
'*  引数　　　: 無し
'*  備考　　　:
'*  更新履歴　: Rev 11.3.31 新規作成  by 宮本
'************************************************************************
	Dim xIdx
	DIm apstrColor
	DIm apstrShiiresakiCd
	DIm apstrKoguchiShiiresakiCd
	DIm apstrShiiresakiNm
	
	'ダミー仕入先CD格納
	apstrShiiresakiCd = -1
	'ダミー小口仕入先CD格納
	apstrKoguchiShiiresakiCd = -1
%>

	<table WIDTH="1000px" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor=<% = GG_TABLE_BORDERCOLOR %> bordercolordark=<% = GG_TABLE_BORDERCOLORDARK %> bordercolorlight=<% = GG_TABLE_BORDERCOLORLIGHT %>>
	<%'ヘッダ部%>
	<tr height="15px">
		<td noWrap width="100px" bgcolor=<% = GG_TABLE_TITLE %> ALIGN="center"><font color="white">食材コード</font></td>
		<td noWrap width="333px" bgcolor=<% = GG_TABLE_TITLE %> ALIGN="center"><font color="white">食材名</font></td>
		<td noWrap width="142px" bgcolor=<% = GG_TABLE_TITLE %> ALIGN="center"><font color="white">規格</font></td>
		<td noWrap width="60px" bgcolor=<% = GG_TABLE_TITLE %> ALIGN="center"><font color="white">単位</font></td>
		<td noWrap width="85px" bgcolor=<% = GG_TABLE_TITLE %> ALIGN="center"><font color="white">出庫数</font></td>
		<td noWrap width="285px" bgcolor=<% = GG_TABLE_TITLE %> ALIGN="center" colspan="2"><font color="white">メモ</font></td>
	</tr>
	<%'明細部%>
	<%For xIdx = 0 To agRecCnt%>
	<%
	'仕入先ヘッダ出力判断
	If agintOrder = 1 Then
		If CLng(agstrTblData(6,xIdx)) <> CLng(apstrShiiresakiCd) Or CLng(agstrTblData(7,xIdx)) <> CLng(apstrKoguchiShiiresakiCd) Then	'仕入先あるいは小口仕入先が変わったか？
			apstrShiiresakiCd = agstrTblData(6,xIdx)
			apstrKoguchiShiiresakiCd = agstrTblData(7,xIdx)
			apstrShiiresakiNm = agstrTblData(8,xIdx)
		%>
				
	<%If CLng(agstrTblData(6,xIdx)) = 0 And CLng(agstrTblData(7,xIdx)) = 0 Then '仕入先CD=0で小口仕入先がNULLの場合は「設定なし」%>
	<tr height="15px">
		<td noWrap width="1000px" bgcolor=<% = GG_TABLE_TITLE %> ALIGN="left" colspan="7"><font color="white">仕入先：小口仕入先設定なし</font></td>
	</tr>
	<%ElseIf CLng(apstrKoguchiShiiresakiCd) <> 0 Then '小口仕入先を設定%>
	<tr height="15px">
		<td noWrap width="1000px" bgcolor=<% = GG_TABLE_TITLE %> ALIGN="left" colspan="7"><font color="white">仕入先：（<%= apstrKoguchiShiiresakiCd %>）<%= apstrShiiresakiNm %></font></td>
	</tr>
	<%ElseIf CLng(apstrShiiresakiCd) <> 0 Then '仕入先を設定%>
	<tr height="15px">
		<td noWrap width="1000px" bgcolor=<% = GG_TABLE_TITLE %> ALIGN="left" colspan="7"><font color="white">仕入先：（<%= apstrShiiresakiCd %>）<%= apstrShiiresakiNm %></font></td>
	</tr>
	<%End If%>
	
		<%
		End If
	End If
	%>
	<tr height="15px" >
		<td noWrap width="100px" bgcolor=<% = GG_TABLE_FIELD %> ALIGN="right"><%= cfSetSpace(agstrTblData(12,xIdx)) %></td>
		<td noWrap width="333px" bgcolor=<% = GG_TABLE_FIELD %> ALIGN="left"><%= cfSetSpace(agstrTblData(13,xIdx)) %></td>
		<td noWrap width="142px" bgcolor=<% = GG_TABLE_FIELD %> ALIGN="left"><%= cfSetSpace(agstrTblData(14,xIdx)) %></td>
		<td noWrap width="60px" bgcolor=<% = GG_TABLE_FIELD %> ALIGN="center"><%= cfSetSpace(agstrTblData(15,xIdx))%></td>
		<%If Not isnull(agstrTblData(17,xIdx)) Then%>
		<td noWrap width="85px" bgcolor=<% = GG_TABLE_FIELD %> ALIGN="right">
			<input name="hidSuryo<%=xIdx%>" value="<% = FormatNumber(agstrTblData(17,xIdx),3,-1,0,0) %>" style="text-align:right; HEIGHT:22px; WIDTH:85px; ime-mode:disabled;" maxlength="8">
		</td>
		<%Else%>
		<td noWrap width="85px" bgcolor=<% = GG_TABLE_FIELD %> ALIGN="right">
			<input name="hidSuryo<%=xIdx%>" value="<% = agstrTblData(17,xIdx) %>" style="text-align:right; HEIGHT:22px; WIDTH:85px; ime-mode:disabled;" maxlength="8">
		</td>
		<%End If%>
		<input type="hidden" name="txtSuryo<%=xIdx%>" value="<% = agstrTblData(17,xIdx) %>">
		<td noWrap width="285px" bgcolor=<% = GG_TABLE_FIELD %> ALIGN="left" colspan="2">
			<input name="hidMemo<%=xIdx%>" value="<% = agstrTblData(25,xIdx) %>" style="text-align:left; HEIGHT:22px; WIDTH:285px;" maxlength="50">
		</td>
		<input type="hidden" name="txtID<%=xIdx%>" value="<% = agstrTblData(2,xIdx) %>">
	</tr>
	<%Next%>
	</table>
<%
end sub
%>

<%
Sub asKekkaTbl_Idou()
'************************************************************************
'*  関数名　　: Sub asKekkaTbl_Idou() 
'*  機能概要　: 検索結果のテーブルHTML文作成（移動）
'*  引数　　　: 無し
'*  備考　　　:
'*  更新履歴　: Rev 11.3.31 新規作成  by 宮本
'************************************************************************
	Dim xIdx
	DIm apstrColor
	DIm apstrShiiresakiCd
	DIm apstrShiiresakiNm
	DIm apstrKoguchiShiiresakiCd
	DIm agintIndex
	Dim xOldCd
	Dim apintIdx
	
	'ダミー仕入先CD格納
	apstrShiiresakiCd = -1
	'ダミー小口仕入先CD格納
	apstrKoguchiShiiresakiCd = -1
%>
    <!--ボタン・件数部-->
	<table ALIGN="center" BORDER="0" CELLSPACING="0" CELLPADDING="0" width="770">
	<tr>
		<td width="20%" align="center">
			<table BORDER="0" CELLSPACING="1" CELLPADDING="1">
			<tr>
				<td NOWRAP align="right" height="15px" valign="middle" width="20%" colspan="6" >
					<input type="button" value="更新" name="btnUpdate" style="width:100px; HEIGHT:25px; background-color:#FF82AB; color:#363636; font-weight:bold; font-size=14;" onclick="if(afChkUpd()){if(afUpdateMsg()){parent.fraCommand.afFrmInfo(1);}}">
				</td>
			</tr>
			<tr>
				<%If (agintRcdNum+cint(agintHyoujiKensu)-1)\agintHyoujiKensu+1<>1 Then%>
				<TD  width=25% align=right>　
					<input type="button" value="前のデータ" name="btnBefore" style="WIDTH: 75px" width=75 onclick="frmMeisai.hidKensakuHoukou.value=2;if(afChkUpd()){afBackNext();}"></td>
				</TD>
				<%Else%>
				<TD width=25%>　
					<LABEL style="WIDTH: 75px" width=75>
					</LABEL>			
				</TD>
				<%End If%>
				<TD width=50% align=center>
					<TABLE width=200 BORDER="1" CELLSPACING="0" CELLPADDING="0"
						   bordercolor		=<% = GG_TABLE_BORDERCOLOR %> 
						   bordercolordark	=<% = GG_TABLE_BORDERCOLORDARK %> 
						   bordercolorlight	=<% = GG_TABLE_BORDERCOLORLIGHT %>>
							<TR>		
							<TD NOWRAP ALIGN="center" bgcolor=<% = GG_TABLE_TITLE %> height=21px>
								<FONT color=white>件数：</FONT>
								<FONT color=white><STRONG><% = aglngTotalData %></STRONG></FONT>
								<FONT color=white>件</font>
								<select name="selPage" onChange="if(afChkUpd()){afMovePage(<%=agintHyoujiKensu%>,this.value);}else{this.value=<%= agintRcdNum/agintHyoujiKensu+1%>;}">
							<%	For apintIdx = 1 To CLng((CLng(aglngTotalData) + agintHyoujiKensu - 1) \ agintHyoujiKensu) 
									If apintIdx = CLng(agintRcdNum / agintHyoujiKensu + 1) Then	
							%>			<option value="<%=apintIdx%>" selected><%=apintIdx%></option>
							<%		Else %>
										<option value="<%=apintIdx%>"><%=apintIdx%></option>
							<%		End If %>
							<%	Next %>
								</select>
								<FONT color=white>
								（<% = agintRcdNum/agintHyoujiKensu+1%> / <% = (Clng(aglngTotalData)+agintHyoujiKensu-1)\agintHyoujiKensu %>ページ）
								</FONT>
							</TD>
							</TR>	
					</TABLE>	
				</TD>
				<TD width=25% align=left>
					<%If agintRcdNum/agintHyoujiKensu+1 < (Clng(aglngTotalData)+agintHyoujiKensu-1)\agintHyoujiKensu Then%>
					<input type="button" value="次のデータ" name="btnAfter" style="WIDTH: 75px" width=75 onclick="frmMeisai.hidKensakuHoukou.value=1;if(afChkUpd()){afBackNext();}">
					<%End If%>
				</TD>
				<TD width=25% align=left>
					<input type="button" value="入力リセット" name="btnReset" onclick="reset();">					
				</TD>
			</tr>
			</table>
		</td>
	</tr>
	</table>

	<table WIDTH="1000px" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor=<% = GG_TABLE_BORDERCOLOR %> bordercolordark=<% = GG_TABLE_BORDERCOLORDARK %> bordercolorlight=<% = GG_TABLE_BORDERCOLORLIGHT %>>
	<tr height="15px">
		<td noWrap width="100px" bgcolor=<% = GG_TABLE_TITLE %> ALIGN="center"><font color="white">食材コード</font></td>
		<td noWrap width="233px" bgcolor=<% = GG_TABLE_TITLE %> ALIGN="center"><font color="white">食材名</font></td>
		<td noWrap width="102px" bgcolor=<% = GG_TABLE_TITLE %> ALIGN="center"><font color="white">規格</font></td>
		<td noWrap width="60px"  bgcolor=<% = GG_TABLE_TITLE %> ALIGN="center"><font color="white">単位</font></td>
		<td noWrap width="85px"  bgcolor=<% = GG_TABLE_TITLE %> ALIGN="center"><font color="white">理論在庫</font></td>
		<td noWrap width="85px"  bgcolor=<% = GG_TABLE_TITLE %> ALIGN="center"><font color="white">移動数</font></td>
		<td noWrap width="135px" bgcolor=<% = GG_TABLE_TITLE %> ALIGN="center"><font color="white">移動先</font></td>
		<td noWrap width="55px"  bgcolor=<% = GG_TABLE_TITLE %> ALIGN="center"><font color="white">ﾘｰﾄﾞﾀｲﾑ</font></td>
		<td noWrap width="150px" bgcolor=<% = GG_TABLE_TITLE %> ALIGN="center"><font color="white">メモ</font></td>
	</tr>
	<%For xIdx = 0 To agRecCnt%>
	<%
	'仕入先ヘッダ出力判断
	If agintOrder = 1 Then
		If CLng(agstrTblData(6,xIdx)) <> CLng(apstrShiiresakiCd) Or CLng(agstrTblData(7,xIdx)) <> CLng(apstrKoguchiShiiresakiCd) Then	'仕入先あるいは小口仕入先が変わったか？
			apstrShiiresakiCd = agstrTblData(6,xIdx)
			apstrKoguchiShiiresakiCd = agstrTblData(7,xIdx)
			apstrShiiresakiNm = agstrTblData(8,xIdx)
		%>
	<%If CLng(agstrTblData(6,xIdx)) = 0 And CLng(agstrTblData(7,xIdx)) = 0 Then '仕入先CD=0で小口仕入先がNULLの場合は「設定なし」%>
	<tr height="15px">
		<td noWrap width="1000px" bgcolor=<% = GG_TABLE_TITLE %> ALIGN="left" colspan="9"><font color="white">仕入先：小口仕入先設定なし</font></td>
	</tr>
	<%ElseIf CLng(apstrKoguchiShiiresakiCd) <> 0 Then '小口仕入先を設定%>
	<tr height="15px">
		<td noWrap width="1000px" bgcolor=<% = GG_TABLE_TITLE %> ALIGN="left" colspan="9"><font color="white">仕入先：（<%= apstrKoguchiShiiresakiCd %>）<%= apstrShiiresakiNm %></font></td>
	</tr>
	<%ElseIf CLng(apstrShiiresakiCd) <> 0 Then '仕入先を設定%>
	<tr height="15px">
		<td noWrap width="1000px" bgcolor=<% = GG_TABLE_TITLE %> ALIGN="left" colspan="9"><font color="white">仕入先：（<%= apstrShiiresakiCd %>）<%= apstrShiiresakiNm %></font></td>
	</tr>
	<%End If%>
		<%
		End If
	End If	
	%>
	<tr height="15px" valign="top" >
		<!--食材コードでキーブレイク-->
		<%If trim(xOldCd) <> trim(agstrTblData(12,xIdx)) Then %>
		<td noWrap width="100px" bgcolor=<% = GG_TABLE_FIELD %> ALIGN="right" nowrap rowspan="<%= agRowSpanCnt %>"><%= cfSetSpace(agstrTblData(12,xIdx)) %></td>
		<td noWrap width="233px" bgcolor=<% = GG_TABLE_FIELD %> ALIGN="left" nowrap rowspan="<%= agRowSpanCnt %>"><%= cfSetSpace(agstrTblData(13,xIdx)) %></td>
		<td noWrap width="102px" bgcolor=<% = GG_TABLE_FIELD %> ALIGN="left" nowrap rowspan="<%= agRowSpanCnt %>"><%= cfSetSpace(agstrTblData(14,xIdx)) %></td>
		<td noWrap width="60px" bgcolor=<% = GG_TABLE_FIELD %> ALIGN="center" nowrap rowspan="<%= agRowSpanCnt %>"><%= cfSetSpace(agstrTblData(15,xIdx))%></td>
		<%If Not isnull(agstrTblData(16,xIdx)) Then%>
		<td noWrap width="85px" bgcolor=<% = GG_TABLE_FIELD %> ALIGN="right" nowrap rowspan="<%= agRowSpanCnt %>"><%= FormatNumber(agstrTblData(16,xIdx),3,-1,0,-1) %></td>
		<%Else%>
		<td noWrap width="85px" bgcolor=<% = GG_TABLE_FIELD %> ALIGN="right" nowrap rowspan="<%= agRowSpanCnt %>"><%= cfSetSpace(agstrTblData(16,xIdx)) %></td>
		<%End if%>
		<%End If%>
		<%If Not isnull(agstrTblData(23,xIdx)) Then%>
		<td noWrap width="85px" bgcolor=<% = GG_TABLE_FIELD %> ALIGN="right">
			<input name="hidSuryo<%=xIdx%>" value="<% = FormatNumber(agstrTblData(23,xIdx),3,-1,0,0) %>" style="text-align:right; HEIGHT:22px; WIDTH:85px; ime-mode:disabled;" maxlength="8">
		</td>
		<%Else%>
		<td noWrap width="85px" bgcolor=<% = GG_TABLE_FIELD %> ALIGN="right">
			<input name="hidSuryo<%=xIdx%>" value="<% = agstrTblData(23,xIdx) %>" style="text-align:right; HEIGHT:22px; WIDTH:85px; ime-mode:disabled;" maxlength="8">
		</td>
		<%End If%>
		<input type="hidden" name="txtSuryo<%=xIdx%>" value="<% = agstrTblData(23,xIdx) %>">
		<td noWrap width="135px" bgcolor=<% = GG_TABLE_FIELD %> ALIGN="left"><% = cfSetSpace(agstrTblData(21,xIdx)) %>
		</td>
		<input type="hidden" name="txtidousakiCd<%=xIdx%>" value="<% = agstrTblData(20,xIdx) %>">
		<td noWrap width="55px" bgcolor=<% = GG_TABLE_FIELD %> ALIGN="left">
			<select name="hidReadTime<%=xIdx%>" style="WIDTH: 55px" >
			<%		for agintIndex=0 to 7 
					if isnull(agstrTblData(27,xIdx)) then %>
					<option value="<% = agintIndex%>"><% = agintIndex %></option>
			<%		else 
						if cint(agstrTblData(27,xIdx)) = cint(agintIndex) then %>
						<option value="<% = agintIndex%>" selected><% = agintIndex %></option>
			<%			else %>
						<option value="<% = agintIndex%>"><% = agintIndex %></option>
			<%			end if
					end if
					next %>
			</select>
		</td>
		<%If isnull(agstrTblData(27,xIdx)) Then%>
		<input type="hidden" name="cmbReadTime<%=xIdx%>" value="<% =-1%>">
		<%Else%>
		<input type="hidden" name="cmbReadTime<%=xIdx%>" value="<% = agstrTblData(27,xIdx) %>">
		<%End If%>
		<td noWrap width="150px" bgcolor=<% = GG_TABLE_FIELD %> ALIGN="left">
			<input name="hidMemo<%=xIdx%>" value="<% = agstrTblData(25,xIdx) %>" style="text-align:left; HEIGHT:22px; WIDTH:150px;" maxlength="50">
		</td>
		<input type="hidden" name="txtID<%=xIdx%>" value="<% = agstrTblData(2,xIdx) %>">
	</tr>
	<%
	'食材コードを変数にセット
    xOldCd = trim(agstrTblData(12,xIdx))
	%>
	<%Next%>
	</table>
<%
End Sub
%>

<%
Sub asEditHTML_hidden()
'************************************************************************
'*  関数名　　: Sub asEditHTML_hidden() 
'*  版数　　　: 11.3.31
'*  機能概要　: HTML文作成（hidden項目）
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2011/03/31 Rev 11.3.31 新規作成  by 宮本
'************************************************************************
%>
	<input type="hidden" name="hidKensakuHoukou" value=1>
	<input type="hidden" name="hidRcdNumber"     value="<%= agintRcdNum %>">
	<input type="hidden" name="hidHyoujiKensu"   value="<%= agintHyoujiKensu %>">
	<input type="hidden" name="hidMeisaiCnt"     value="<%= agRecCnt %>">
	<input type="hidden" name="hidKigyoCd"       value="<%= aglngKigyoCd %>">
	<input type="hidden" name="hidComType"       value="<%= agintComType %>">
	<input type="hidden" name="TaisyoFrom_Year"  value="<%= left(agstrTaisyoYMD,4) %>">
	<input type="hidden" name="TaisyoFrom_Month" value="<%= mid(agstrTaisyoYMD,6,2) %>">
	<input type="hidden" name="TaisyoFrom_Day"   value="<%= mid(agstrTaisyoYMD,9,2) %>">
	<input type="hidden" name="selButsuryu"      value="<%= Request("selButsuryu") %>">
	<input type="hidden" name="hidNyuryoku"      value="<%= agintNyuryoku %>">
	<input type="hidden" name="selNyusyukko"     value="<%= agstrNyusyukko %>">
	<input type="hidden" name="selToriatsukai"   value="<%= Request("selToriatsukai") %>">
	<input type="hidden" name="selIdousaki"      value="<%= Request("selIdousaki") %>">
	<input type="hidden" name="selShiiresaki"    value="<%= Request("selShiiresaki") %>">
	<input type="hidden" name="selLocation"      value="<%= Request("selLocation") %>">
	<input type="hidden" name="selDaibunrui"     value="<%= agstrDaibunruiCd %>">
	<input type="hidden" name="txtSyokuFrom"     value="<%= agstrFoodCdFrom %>">
	<input type="hidden" name="txtSyokuTo"       value="<%= agstrFoodTo %>">
	<input type="hidden" name="txtSyokuNm"       value="<%= agstrFoodName %>">
	<input type="hidden" name="radHyoujiJouken"  value="<%= agintHyoujiJouken %>">
	<input type="hidden" name="radOrder"         value="<%= agintOrder %>">
	<input type="hidden" name="hidSysDate"       value="<%= apstrSysDate %>">
	<input type="hidden" name="hidSessionID"     value="<%= agstrSessionID %>">
	</form>
	</center>
	</body>
	</html>
<%
end sub
%>

<%
Sub asErrorHTML_DATA()
'************************************************************************
'*  関数名　　: Sub asErrorHTML_NM() 
'*  版数      : 11.3.31
'*  機能概要　: Dbエラー時のHTML文作成
'*  引数　　　: apintErrorNumber:エラーの種類
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2011/03/31 Rev 11.3.31 新規作成  by 宮本
'************************************************************************

	'HTML作成

	if agintEditFlg<> 3 then
	'☆☆☆　Satus表示　☆☆☆☆
		call csSetPGSTATUS_F()
		call csClsPGSTATUS()
	'☆☆☆　Satus表示　☆☆☆☆
	end if
%>

	<body onload="CommandRedrawNone();">
		<center>
		<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
		<tr align="center"><td NOWRAP align="center">
		<%select case apintError%>
		<%case SQL_DATA_NONE%>
			<font color="red"><strong>検索データはありませんでした</strong></font>
		<%case 1%>
			<font color="red"><strong>検索データはありませんでした</strong></font>
		<%case 2%>
			<font color="red"><strong>WK更新に失敗しました</strong></font>
		<%case 3%>
			<font color="red"><strong>更新に失敗しました</strong></font>
		<%case 4%>
			<font color="red"><strong>他ユーザからの更新がありました。<br>再度検索からやり直してください。</strong></font>
		<%case else%>	
			<font color="red"><strong>処理がタイムアウトになりました。<br>時間をおいて再度実行してください</strong></font>	
		<%end select%>

		</td></tr></table></center>
	</body>
	</html>
<%	
end sub
%>

<%
Sub asMsgHTML(apstrMsg1,apstrMsg2)
'************************************************************************
'*  関数名      : Sub asMsgHTML()
'*  機能概要    : メッセージHTML文作成
'*  引数        : apstrMsg1
'*              : apstrMsg2
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴　　: 2011/03/31 Rev 11.3.31 新規作成  by 宮本
'*  　　　　　　: Rev 22.1.4 No.265 ASPIT売上・在庫棚卸・損益機能のマルチブラウザ対応（優先度：中）（s-1126） by 井上
'************************************************************************

	'HTML作成
	%>
	<BODY onload="CommandRedrawNone()">	
	<CENTER>
	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
		<tr align="center">
			<td NOWRAP align="center">
			<center>
				<font color="red" >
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
End Sub
%>

<script Language="JavaScript">
<!--
// 表示ページ選択セレクトボックス変更イベントハンドラ
function afMovePage(apHyoujiKensu,apintPage)
{
	ajDisable(true);
	document.frmMeisai.hidKensakuHoukou.value = 1;
	document.frmMeisai.hidRcdNumber.value = apHyoujiKensu * (apintPage - 2);
	document.frmMeisai.action='meisai.asp?hidEditFlg=4';
	document.frmMeisai.submit();
}

function ajDisable(bMode)
{
	if(bMode) {
	    parent.fraCommand.imgKensaku.setAttribute("disabled", true);
	    parent.fraCommand.imgKoushin.setAttribute("disabled", true);
	    parent.fraCommand.imgPreview.setAttribute("disabled", true);
	    parent.fraCommand.imgDownLoad.setAttribute("disabled", true);
		parent.fraCommand.imgKensaku.src = "../images/kensakukaishi_disable.gif";
		parent.fraCommand.imgKoushin.src = "../images/koushin_disable.gif";
		parent.fraCommand.imgPreview.src = "../images/preview_disable.gif";
		parent.fraCommand.imgDownLoad.src = "../images/downLoad_disable.gif";
        <%	Select Case agblnResultFlg
                Case BUTTON_NEXT %>
                        document.frmMeisai.btnAfter.setAttribute("disabled", true);
        <%		Case BUTTON_BACK %>
                        document.frmMeisai.btnBefore.setAttribute("disabled", true);
        <%		Case BUTTON_BOTH %>
                        document.frmMeisai.btnBefore.setAttribute("disabled", true);
                        document.frmMeisai.btnAfter.setAttribute("disabled", true);
        <%	End Select %>
	}
	else {
	    parent.fraCommand.imgKensaku.removeAttribute("disabled");
	    parent.fraCommand.imgKoushin.removeAttribute("disabled");
	    parent.fraCommand.imgPreview.removeAttribute("disabled");
	    parent.fraCommand.imgDownLoad.removeAttribute("disabled");
		parent.fraCommand.imgKensaku.src = "../images/kensakukaishi.gif";
		parent.fraCommand.imgKoushin.src = "../images/koushin.gif";
		parent.fraCommand.imgPreview.src = "../images/preview.gif";
		parent.fraCommand.imgDownLoad.src = "../images/downLoad.gif";
        <%	Select Case agblnResultFlg
                Case BUTTON_NEXT %>
                        document.frmMeisai.btnAfter.removeAttribute("disabled");
        <%		Case BUTTON_BACK %>
                        document.frmMeisai.btnBefore.removeAttribute("disabled");
        <%		Case BUTTON_BOTH %>
                        document.frmMeisai.btnBefore.removeAttribute("disabled");
                        document.frmMeisai.btnAfter.removeAttribute("disabled");
        <%	End Select %>
	}
}
-->
</script>
