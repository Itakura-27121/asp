<%@ Language=VBScript %>
<% option explicit%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/dispStatus.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp"-->
<!--#INCLUDE FILE="../../common/fccommon.asp"-->
<%
Response.Buffer = TRUE 

Dim rptServer
Dim fName
Dim bRunSuccess
Dim bHeaderAdded
Dim iWhichRpt

'************************************************************************
'*  ファイル名  : crw.asp
'*  機能概要    : オーダブック作成のプレビュー画面を表示
'*  備考        :
'*  更新履歴    : 2001/02/24 Ver 001 版数を001とする  by 大谷
'*              : 2001/11/21 Ver 002 業態によるｵｰﾀﾞｰﾌﾞｯｸ登録を可能に  by 高松
'*              : 2004/03/03 Ver 003 食材コード表示機能追加対応  by toho大森
'*              : 2005/06/17 Ver 004 配送部門、ﾀｲﾄﾙ選択対応  by 山村
'*              : 2006/12/01 Rev6.12.1 発注入力画面とのｿｰﾄ順の違いに対応 by 安倍
'*              : 2007/06/14 Ver 7.6.14 オーダーブックA4版レイアウト変更対応
'*              :                       エラーログ出力追加     by 飯塚
'*              : 2009/12/16 Rev9.11.24 バグ対応(半製品を表示しない) by 池松
'*              : 2010/03/22 Rev10.3.22 ｼﾞｰ、ｻﾞｰ、SVR対応、SVF化対応 by 宮本
'*              : Rev 21.12.10 No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114）・No6 by 吉村
'************************************************************************
%>

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = Master_StyleSheet %>">
<title>オーダブック印刷</title>
<script language="javascript">
<!--  
//ブラウザの戻るボタンを無効化
history.forward();

function ajButtonOn(){
	parent.opener.document.imgKensaku.removeAttribute("disabled");
	parent.opener.document.imgKensaku.src="../images/kensakukaishi.gif";
	parent.opener.document.imgShiiresakiPreview.removeAttribute("disabled");
	parent.opener.document.imgShiiresakiPreview.src="images/shiiresakipreview.gif";

	//検索時のコード出力区分が2(業者食材コード)の場合は仕入先プレビューのみ使用可 → 追加
	if (<%=Request("hidCodePrn2")%>==2){
		parent.opener.document.imgPreview.setAttribute("disabled", true);
		parent.opener.document.imgPreview.src='../images/preview_disable.gif';}
	else{
		parent.opener.document.imgPreview.removeAttribute("disabled");
		parent.opener.document.imgPreview.src="../images/preview.gif";}
}
function asCloseWin()
    {
        top.window.close();
    }
    
//-->
</script>
<%

'Response.Write Request.QueryString("hidPage")
'Response.Write Request.QueryString("hidDate")
'Response.Write Request.QueryString("hidTime")

Dim apstrSysDate		'ｼｽﾃﾑ日付
Dim apstrSessionID		'ｾｯｼｮﾝID

Dim apstrUserID			'ﾕｰｻﾞｰID
Dim apintKigyoCd		'企業CD
Dim apintTenpoCd		'店舗CD
Dim apintHakkoKbn		'発行区分
Dim agintTenpoKbn		'店舗区分（0：店舗 1:本部）
Dim agstrSelHacchu		'選択店舗CD
Dim agintSelHacchuCnt	'選択店舗件数

'*** 2001/11/21 add start takamatsu ***
Dim agintComType		'利用者区分
Dim agintJyokenKbn		'検索条件
Dim aghidKigyoCd 		'企業コード
'*** 2001/11/21 add end takamatsu ***	

'*** 20012/01/21 add start takamatsu ***	
Dim aghidKigyoNm 		'企業名称
'*** 20012/01/21 add end takamatsu ***	

Dim agintCodePrn		'コード出力区分
Dim apAllCnt

	Dim apstrKigyoCd				'企業CD
	Dim apstrTenpoCd				'店舗CD
	Dim apstrKigyoKbn				'店舗区分

	Dim apstrKigyoCdCSV				'企業CDCSV
	Dim apstrTenpoCdCSV				'店舗CDCSV
	
	Dim agstrData					'ｺｰﾄﾞ出力
	
	Dim agstrPrcID          'プログラムID

call main

Sub Main()
'************************************************************************
'*  関数名　　: Sub asMain() 
'*  版数　　　: 001
'*  機能概要　: メイン処理
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/01/17 Ver 001 版数を001とする  by 大谷
'************************************************************************

	'セッションチェック
	if not cfSessionChk then exit sub
	
	apstrKigyoCd		= Trim(CStr(Session("wk_ComCD")))				'企業CD
	apstrTenpoCd		= Trim(CStr(Session("wk_BrcCD")))				'店舗CD
	apstrKigyoKbn       = Trim(CStr(Session("wk_ComType")))				'企業区分
	
'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_H()
	apcntStatus = 20
'☆☆☆　Satus表示　☆☆☆☆

	'帳票作成処理開始ﾒｯｾｰｼﾞ制御関数
	'call csClrRPTSTATUS()
	'帳票作成処理開始ﾒｯｾｰｼﾞ表示
	'call csSetRPTSTATUS()

	call afOpenRpt
	
end sub


function afOpenRpt()
'************************************************************************
'*  関数名　　: function afOpenRpt() 
'*  版数　　　: 003
'*  機能概要　: レポート表示
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/02/09 Ver 001 版数を001とする  by 大谷
'*  　　　　　: 2001/11/21 Ver 002 業態によるｵｰﾀﾞｰﾌﾞｯｸ登録を可能に  by 高松
'*  　　　　　: 2002/01/21 Ver 003 仕入先の場合、企業名の表示を変更  by 高松
'*  　　　　　: 2004/03/03 Ver 004 食材コード表示機能追加対応  by toho大森
'*            : 2007/06/18 Ver 7.6.14 オーダーブックA4版レイアウト変更対応 by 飯塚
'*            : 2007/06/26 Ver 7.6.14 仕入先ﾌﾟﾚﾋﾞｭｰ時のorder by条件に仕入先CD追加 by 飯塚
'*          　: 2010/03/22 Rev10.3.22 ｼﾞｰ、ｻﾞｰ、SVR対応、SVF化対応 by 宮本
'************************************************************************
Dim xSql
Dim xKigyo
Dim xOrderBy

	Dim xobjSvf		'帳票エンジン

	on error resume next
	
	apstrSysDate	= cfSetDatetime()			'ｼｽﾃﾑ日付
	
	'データベース接続
	call cfConnectDatabase

	'操作監視履歴作成処理－検索実行時にログ作成
	call cfSrchWriteLog(false,apstrSysDate)

	'プログラムID
	agstrPrcID = Right(Session("PROCID"),1)

	select case agstrPrcID
	case "0"			'通常
		agintTenpoKbn	= Request("hidTenpoKbn")		'店舗区分
		apintKigyoCd	= Request("hidKigyoCd")			'企業コード
	case "1"			'ｼﾞｰ
		agintTenpoKbn	= Request("hidTenpoKbn")		'店舗区分
		apintKigyoCd	= Request("hidKigyoList")		'企業コード
	case "2"			'ｻﾞｰ
		agintTenpoKbn	= Request("hidTenpoKbn")		'店舗区分
		apintKigyoCd	= Request("hidKigyoList")		'企業コード
	case "3"			'SVR
		agintTenpoKbn	= 1								'店舗区分
		apintKigyoCd = left(Request("selTenpoList"),8)			'企業コード
	end select

	apstrSessionID	= Request("hidSessionId")	'ｾｯｼｮﾝID
'	apintKigyoCd	= Request("hidKigyoCd")		'企業CD
	apintTenpoCd	= Request("hidTenpoList")	'店舗CD
	apintHakkoKbn	= Request("hidHakkoKbn")	'発行区分
	agstrSelHacchu	= Request("hidMeisai")		'発注分類CD
	agintSelHacchuCnt= Request("hidMeisaiCnt")
	
	'*** 20012/01/21 add start takamatsu ***	
	aghidKigyoNm	= Request("hidKigyoNm")		'企業名称
	'*** 20012/01/21 add end takamatsu ***	
	
	'*** 2001/11/21 add start takamatsu ***
	agintJyokenKbn = Request("hidJyoken")		'検索条件
	agintComType = cstr(Session("wk_ComType"))	'利用者区分
	if agintComType = CON_SIIRE then '【仕入先】
		aghidKigyoCd = Request("hidKigyoList")	'企業コード
	end if

	agintCodePrn = Request("hidCodePrn2")		'検索時コード出力区分 → 追加

	'CSV作成処理
	select case agstrPrcID
	case "0"				'通常
		'企業コードCSV格納
		apstrKigyoCdCSV = Request("hidKigyoCd")		'企業コードCSV

		'業態or店舗CSV格納
		apstrTenpoCdCSV = Request("hidTenpoList")	'業態or店舗コードCSV
	case "1","2"			'ｼﾞｰ、ｻﾞｰ		
		'企業コードCSV格納
		apstrKigyoCdCSV = Request("hidKigyoList")	'企業コードCSV

		'業態or店舗CSV格納
		apstrTenpoCdCSV = Request("hidTenpoList")	'業態or店舗コードCSV
	case "3"				'SVR		
		'企業コードCSV格納
		apstrKigyoCdCSV = Request("hidKigyoCd")		'企業コードCSV

		'業態or店舗CSV格納
		apstrTenpoCdCSV = Request("hidTenpoList")	'業態or店舗コードCSV
	end select

'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_Bar(1)
'☆☆☆　Satus表示　☆☆☆☆

	if agintComType = CON_SIIRE then 
		xKigyo=aghidKigyoCd
	else
		select case agstrPrcID
		case "0"
			xKigyo=apintKigyoCd
		case "1","2","3"
			xKigyo=apstrKigyoCdCSV
		end select
	end if

'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_Bar(1)
'☆☆☆　Satus表示　☆☆☆☆
	apAllCnt=0
	'仕入先分WK出力
	if Not(afCreateWk(0,xKigyo)) then exit function

'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_Bar(1)
'☆☆☆　Satus表示　☆☆☆☆
	
	if cint(agintJyokenKbn)=2 and  agintComType <> CON_SIIRE then
		'配送部門分WK出力
		if Not(afCreateWk(1,xKigyo)) then exit function
	end if
	
	'下記の処理は仕入先以外
	if agintComType <> CON_SIIRE then 
		'企業CDL、企業名称L更新処理
		If Not cfGetRptDispConfKigyo(apstrKigyoCd, apstrTenpoCd, apstrKigyoKbn, False) Then
				'エラー
				Call csOutputLogTxt(err.number, "afOpenRpt(crw.asp):帳票表示設定取得エラー(" & err.Description & ")", "Error","gmr270")
				call asDispHTML(2)
				Exit function
		end if
	end if
	'データベース接続解除
'	call cfCloseDatabase

'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_Bar(5)
'☆☆☆　Satus表示　☆☆☆☆
	

'2005/01/14 ストアド廃止 by yamamura
	'ワークテーブルの作成：パラメータ(コード出力区分)追加
'	if agintComType = CON_SIIRE then '【仕入先】	2002/04/01	miyagi
'		xSql = "execute PM_ｵｰﾀﾞﾌﾞｯｸ作成取得仕入 '" & apstrSessionID & "','" & apstrSysDate & "'," _
'			 & "" & aghidKigyoCd & "," & apintTenpoCd & "," & apintHakkoKbn & "," & agintTenpoKbn & "," _
'			 & "'" & agstrSelHacchu & "', " & agintSelHacchuCnt & "," _
'			 & cInt(agintJyokenKbn) & ", " & cInt(agintComType) & "," & apintKigyoCd & "," _
'			 & agintCodePrn
'		xKigyo=aghidKigyoCd
'	else
'		xSql = "execute PM_ｵｰﾀﾞﾌﾞｯｸ作成取得 '" & apstrSessionID & "','" & apstrSysDate & "'," _
'			 & "" & apintKigyoCd & "," & apintTenpoCd & "," & apintHakkoKbn & "," & agintTenpoKbn & "," _
'			 & "'" & agstrSelHacchu & "', " & agintSelHacchuCnt & "," _
'			 & cInt(agintJyokenKbn) & ", " & cInt(agintComType) & ",0" & ","  & agintCodePrn
'		xKigyo=apintKigyoCd
'	end if
	'*** 2001/11/21 add end takamatsu ***
'	objRS.Open xSql,objConn

'	if err.number <> 0 then
'		call asDispHTML(99)
'		exit function			
'	end if

	'ワークテーブルのデータ存在チェック 
'	xSql = "select * from WM_ｵｰﾀﾞﾌﾞｯｸ作成 "
'	xSql = xSql & " Where SESSIONID='" & apstrSessionID & "' and 作成日時='" & apstrSysDate & "'"
	
	
	'☆ 仕入伝票該当データ存在チェック
'	objRS.Open xSql,objConn

'	if objRS.EOF then
'	if clng(xCnt)=0 then
'		objRS.close
'		call asDispHTML(1)
'		exit function
'	end if		
			
	'ｱｸﾃｨﾌﾞﾚﾎﾟｰﾄ作成
	'★★★★ここから★★★★★

'		Set rptServer = CreateObject(AR_GMR270 & ".ReportServer")
'		Set rptServer = server.CreateObject(AR2_COMMON & ".RptServer")

'		iWhichRpt = CInt(Request.QueryString("cboReport"))

'		rptServer.Report = cint(RPT_GMR270)
'		rptServer.rptConnectString = DB_CONNECTSTRING_ARPT

'		rptServer.EnhancedLogging=False
'		rptServer.RptPath = RPT_OUTPUT_PATH
		
'		xSql = " SELECT WM_ｵｰﾀﾞﾌﾞｯｸ作成.* FROM WM_ｵｰﾀﾞﾌﾞｯｸ作成" 
		xSql = " SELECT SVM_ｵｰﾀﾞｰﾌﾞｯｸ作成.*" 
		xSql = xSql & "     , RIGHT('00000000' + CONVERT(Varchar,改ページCD), 8) AS 改ページキー0"
		If Request.QueryString("xFlg") = 1 AND Request("rdoSize")="A4" Then
			xSql = xSql & "     , RIGHT('00000000' + CONVERT(Varchar,仕入先CD), 8) AS 改ページキー1"
			xSql = xSql & "     , RIGHT('00000000' + CONVERT(Varchar,仕入先CD), 8) AS 改ページキー2"
		End If
		xSql = xSql & "     ," & Request("selTitleList") & " AS タイトル区分"
		xSql = xSql & " FROM SVM_ｵｰﾀﾞｰﾌﾞｯｸ作成" 
		if cint(agintJyokenKbn)=1 then    
		'業態
			xSql = xSql & " LEFT JOIN (SELECT * FROM M_使用食材選択 WHERE 企業CD In(" & xKigyo & ") AND 区分=0) WK_業態使用食材" & _   
			       " ON SVM_ｵｰﾀﾞｰﾌﾞｯｸ作成.店舗CD=WK_業態使用食材.KeyCD" & _   
			       " AND SVM_ｵｰﾀﾞｰﾌﾞｯｸ作成.食材CD=WK_業態使用食材.企業食材CD" 
		end if
		xSql = xSql & _ 
			   " WHERE SESSIONID = '" & apstrSessionID & "' AND 作成日時='" & apstrSysDate & "'" 
			   
		if cint(agintJyokenKbn)=1 then    
		'業態
			xSql = xSql & _ 
				   " AND WK_業態使用食材.企業食材CD IS NULL"  
		end if 
		
		if cint(apintHakkoKbn)=1 then
			xOrderBy=""		
		else
			xOrderBy=",仕入先CD"	
		end if
		
		if Request("rdoSize")="B4" and Request("hidPhase")="1" then	
			xSql = xSql & " order by 改ページCD,優先順位" & xOrderBy &",食材優先順位,大分類CD,食材CD"
		else
			xSql = xSql & " order by 改ページCD,優先順位" & xOrderBy &",食材優先順位,大分類CD,中分類CD,食材CD"
		end if

		rptServer.SQL = xSql

		'ﾊﾟﾗﾒｰﾀ指定(ﾍﾟｰｼﾞ・日付・時間・企業名・店舗名)
'		rptServer.PagePtn = Request("hidPage")
'		rptServer.DatePtn = Request("hidDate")
'		rptServer.timePtn = Request("hidTime")
		
		'*** 20012/01/21 update start takamatsu ***	
'		if agintComType = CON_SIIRE then '【仕入先】
'			rptServer.gmr270_KigyoNm = aghidKigyoNm
'		else
'			rptServer.gmr270_KigyoNm = aghidKigyoNm	'Session("Wk_ComName")
'		end if
		'*** 20012/01/21 update end takamatsu ***	
'		rptServer.gmr270_TenpoNm = Request("hidTenpoNm")
'		rptServer.gmr270_JyokenKbn = Request("hidJyoken")

'		rptServer.gmr270_CodePrn = cstr(agintCodePrn)	'検索時コード出力区分 → 追加

		'デバッグ用のログを出力します。
'		rptServer.Debugging = false
'		if Request("rdoSize")="A4" then
'			if Request("hidPhase")="" then
'				rptServer.RPXName = ("gmr270_A4.rpx")
'			else
'				rptServer.RPXName = ("gmr270_A4_2.rpx")
'			end if
'		else
'			if Request("hidPhase")="" then
'				rptServer.RPXName = ("gmr270_B4.rpx")
'			else
'				rptServer.RPXName = ("gmr270_B4_2.rpx")
'			end if
'		end if
'		rptServer.SQL=xSql
'		rptServer.CommandTime = RPT_TIMEOUT
'		rptServer.ConnectString = DB_CONNECTSTRING_ARPT
'		rptServer.RptPath = RPT_OUTPUT_PATH
'		rptServer.RpxPath = RPX_PATH
		'ﾊﾟﾗﾒｰﾀ指定(ﾍﾟｰｼﾞ・日付・時間・指定日・日付指定・出力区分)
'		rptServer.PagePtn = Request("hidPage")
'		rptServer.DatePtn = Request("hidDate")
'		rptServer.TimePtn = Request("hidTime")
		'WebサーバーにRDFファイルを保存し、ファイル名を取得します。
'		fname = rptServer.SaveToRDFFile()

	'帳票エンジンのオブジェクト生成
	Set xobjSvf = New SvfAccessor
	
	'レイアウトファイル名
	if Request("rdoSize")="A4" then
		if Request("hidPhase")="" then
			xobjSvf.pLayoutFileName = "gmr270_A4_1.xml"
		else
			xobjSvf.pLayoutFileName = "gmr270_A4_2.xml"
		end if
	else
		if Request("hidPhase")="" then
			xobjSvf.pLayoutFileName = "gmr270_B4_1.xml"
		else
			xobjSvf.pLayoutFileName = "gmr270_B4_2.xml"
		end if
	end if
	'データ抽出SQL
	xobjSvf.pSql = xSql
	
	'出力形式(ページ,日付,時間)
	xobjSvf.SetFormat Request("hidPage"), Request("hidDate"), Request("hidTime")
	if xobjSvf.pLayoutFileName <> "gmr270_B4_2.xml" then
		'直接設定
		xobjSvf.AddItemAssign "ｺｰﾄﾞ出力", cstr(agintCodePrn)	'検索時コード出力区分 → 追加
	end if
	'直接設定
	xobjSvf.AddItemAssign "処理区分", Request.QueryString("xFlg")	'仕入先プレビュー → 1、プレビュー → 2
	'帳票出力処理実行
	fName = xobjSvf.Execute()
	bRunSuccess = (fName <> "")
	iWhichRpt = CInt(Request.QueryString("cboReport"))
	
	'オブジェクトの破棄
	Set xobjSvf = Nothing

'☆☆☆　Satus表示　☆☆☆☆
		call csSetPGSTATUS_F()
		call csClsPGSTATUS()
'☆☆☆　Satus表示　☆☆☆☆

%>
<script language="javascript">
<!--
ajButtonOn();
//-->
</script>
<%

		'レポートを作成します。
'		bRunSuccess = rptServer.RunReport()

'		fName = rptServer.FileName
				
'		If  bRunSuccess  Then ' 成功
'		if fname<>"" then
			'ActiveX Controlのコードを作成します。
'			call cfSrchWriteEndLog(false,apstrSysDate)	
'			Call SendActiveXHTML(true,"opener.parent.fraCommand.afFrmInfo(" & Request.QueryString("xFlg") & ");")
'		Else '<!-- rptServer.RunReport() 失敗 -->
			
'			Call SendRunReportError()
'		End If
			
'		Set rptServer = Nothing

	'帳票表示HTMLの生成
	If bRunSuccess Then
'		Call SendActiveXHTML_PDF(true, "parent.fraCommand.afPreview(1);")
		Call SendActiveXHTML_PDF(true, "opener.parent.fraCommand.afFrmInfo(" & Request.QueryString("xFlg") & ");")
	Else
		Call SendRunReportError()
	End If

		Call CloseAndCleanup()

	'★★★★ここまで★★★★★

    'データベース接続解除
	call cfCloseDatabase
	
	
end function

%>

<% 
function afCreateWk(pKbn,xKigyo)
'************************************************************************
'*  関数名　　: afCreateWk() 
'*  版数　　　: 001
'*  機能概要　: WK作成部分をafOpenRptより分離
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2005/06/16 Ver 001 版数を001とする  by 山村
'*            : 2007/06/18 Ver 7.6.14 オーダーブックA4版レイアウト変更対応 by 飯塚
'*            : 2007/06/26 Ver 7.6.14 サザビーの場合、規格は出力しないよう修正 by 飯塚
'*			  : 2009/11/24 Rev9.11.24 閉店非表示対応 by 池松
'*          　: 2010/03/22 Rev10.3.22 ｼﾞｰ、ｻﾞｰ、SVR対応、SVF化対応 by 宮本
'************************************************************************
Dim xSql			'SQL文
Dim xCnt
Dim xstrItemKigyoCD_L	'企業CDL
Dim xstrItemKigyoNM_L	'企業名称L
Dim xstrItemKigyoDisp_R	'企業名称R
Dim xstrItemTenpoNM		'店舗名称
Dim xstrJoinSql

'---- add-sta (Rev 9.11.24) by y.ikematsu ----
Dim xstrDateG_F     '決算月
'---- add-end (Rev 9.11.24) by y.ikematsu ----

on error resume next

	afCreateWk=false

'---- add-sta (Rev 9.11.24) by y.ikematsu ----
	'決算月取得
	xstrDateG_F = afGetHiduke()
'---- add-end (Rev 9.11.24) by y.ikematsu ----
	
	'----------------------------------------------
	'　帳票表示設定を取得
	'----------------------------------------------
'	If Not cfGetRptDispConf(apstrKigyoCd, apstrTenpoCd, apstrKigyoKbn, "M_店舗", "企業CD", "店舗CD" _
'						, xstrJoinSql, xstrItemKigyoCD_L, xstrItemKigyoNM_L, xstrItemKigyoDisp_R _
'						, xstrItemTenpoNM, False) Then
		'エラー
'		Call csOutputLogTxt(err.number, "afCreateWk(crw.asp):帳票表示設定取得エラー(" & err.Description & ")", "Error","gmr270")
'		call asDispHTML(99)
'		Exit function
'	End If
	
	'SQL作成
	'Insert項目
'	xSql = "INSERT INTO WM_ｵｰﾀﾞﾌﾞｯｸ作成 ( "
	xSql = "INSERT INTO SVM_ｵｰﾀﾞｰﾌﾞｯｸ作成 ( "
	xSql = xSql & " SESSIONID"
	xSql = xSql & ",作成日時"
	xSql = xSql & ",業店区分"
	xSql = xSql & ",出力ﾊﾟﾀｰﾝ"
	xSql = xSql & ",ｺｰﾄﾞ出力ﾌﾗｸﾞ"
	xSql = xSql & ",備考"
	xSql = xSql & ",改ページCD"
	xSql = xSql & ",企業CD"
	xSql = xSql & ",企業名称L"
	xSql = xSql & ",店舗CD"
	xSql = xSql & ",店舗名称"
	xSql = xSql & ",店舗TEL"
	xSql = xSql & ",店舗FAX"
	xSql = xSql & ",発注分類CD"
	xSql = xSql & ",発注分類名称"
	xSql = xSql & ",仕入先CD"
	xSql = xSql & ",仕入先名称"
	xSql = xSql & ",優先順位"
	
'	if cint(agintJyokenKbn)=2 then
'		xSql = xSql & ",発注曜日1"
'		xSql = xSql & ",発注曜日2"
'		xSql = xSql & ",発注曜日3"
'		xSql = xSql & ",発注曜日4"
'		xSql = xSql & ",発注曜日5"
'		xSql = xSql & ",発注曜日6"
'		xSql = xSql & ",発注曜日7"
'	end if

	xSql = xSql & ",食材CD"
	xSql = xSql & ",商品名称"
	xSql = xSql & ",規格"
	xSql = xSql & ",発注単位"
	xSql = xSql & ",大分類CD"
	xSql = xSql & ",大分類名称"
	xSql = xSql & ",中分類CD"
	xSql = xSql & ",ﾌｪｰｽﾞ"
	xSql = xSql & ",ﾀｲﾄﾙCD"
	xSql = xSql & ",ﾀｲﾄﾙ1"
	xSql = xSql & ",ﾀｲﾄﾙ2"
	xSql = xSql & ",食材優先順位"
	xSql = xSql & ",取扱開始日"
	xSql = xSql & ",取扱終了日)"
	
	'取得項目
	xSql = xSql & " SELECT"
	xSql = xSql & " '" & apstrSessionID & "'"
	xSql = xSql & ",'" & apstrSysDate & "'"
	xSql = xSql & "," & agintJyokenKbn 
	xSql = xSql & "," & apintHakkoKbn
	xSql = xSql & "," & agintCodePrn 
	xSql = xSql & ",M_企業修正.備考"
	xSql = xSql & ",CASE OB表改ﾍﾟｰｼﾞ有無"
	xSql = xSql & " WHEN 0 THEN RIGHT('0000'+CONVERT(VARCHAR,TBL_ｵｰﾀﾞﾌﾞｯｸ.KEYCD),4)+RIGHT('0000'+CONVERT(VARCHAR,TBL_ｵｰﾀﾞﾌﾞｯｸ.発注分類CD),4)+'000000000000'"
	xSql = xSql & " ELSE RIGHT('0000'+CONVERT(VARCHAR,TBL_ｵｰﾀﾞﾌﾞｯｸ.KEYCD),4)+RIGHT('0000'+CONVERT(VARCHAR,TBL_ｵｰﾀﾞﾌﾞｯｸ.発注分類CD),4)+RIGHT('0000'+CONVERT(VARCHAR,仕入先優先順位),4)"
	if cint(pKbn)=0 then
		xSql = xSql & "+RIGHT('00000000'+CONVERT(VARCHAR,TBL_食材.仕入先CD),8) END"
	else
		xSql = xSql & "+RIGHT('00000000'+CONVERT(VARCHAR,TBL_食材.配送部門CD),8) END"
	end if
	xSql = xSql & ",M_企業.企業CD"
	xSql = xSql & ",M_企業.企業略称"
	xSql = xSql & ",TBL_ｵｰﾀﾞﾌﾞｯｸ.KEYCD"
	xSql = xSql & ",TBL_KEY.KEY名称"
	xSql = xSql & ",TBL_KEY.電話番号"
	xSql = xSql & ",TBL_KEY.FAX番号"
	xSql = xSql & ",TBL_ｵｰﾀﾞﾌﾞｯｸ.発注分類CD"
	xSql = xSql & ",発注分類名称"
	if cint(pKbn)=0 then
		xSql = xSql & ",M_企業仕入先.仕入先CD"
		xSql = xSql & ",M_企業仕入先.仕入先略称"
	else
		xSql = xSql & ",TBL_食材.配送部門CD"
		xSql = xSql & ",WK_配送.配送部門名"
	end if
	if cint(apintHakkoKbn)=1 then
		xSql = xSql & ",TBL_ｵｰﾀﾞﾌﾞｯｸ.優先順位"
	else
		xSql = xSql & ",仕入先優先順位"
	end if	
'	if cint(agintJyokenKbn)=2 then
'			xSql = xSql & ",CASE VM_配送店舗.納品日1 WHEN 1 THEN '日' WHEN 2 THEN '月'  WHEN 3 THEN '火'  WHEN 4 THEN '水'  WHEN 5 THEN '木'  WHEN 6 THEN '金'  WHEN 7 THEN '土' ELSE '' END"
'			xSql = xSql & ",CASE VM_配送店舗.納品日2 WHEN 1 THEN '日' WHEN 2 THEN '月'  WHEN 3 THEN '火'  WHEN 4 THEN '水'  WHEN 5 THEN '木'  WHEN 6 THEN '金'  WHEN 7 THEN '土' ELSE '' END"
'			xSql = xSql & ",CASE VM_配送店舗.納品日3 WHEN 1 THEN '日' WHEN 2 THEN '月'  WHEN 3 THEN '火'  WHEN 4 THEN '水'  WHEN 5 THEN '木'  WHEN 6 THEN '金'  WHEN 7 THEN '土' ELSE '' END"
'			xSql = xSql & ",CASE VM_配送店舗.納品日4 WHEN 1 THEN '日' WHEN 2 THEN '月'  WHEN 3 THEN '火'  WHEN 4 THEN '水'  WHEN 5 THEN '木'  WHEN 6 THEN '金'  WHEN 7 THEN '土' ELSE '' END"
'			xSql = xSql & ",CASE VM_配送店舗.納品日5 WHEN 1 THEN '日' WHEN 2 THEN '月'  WHEN 3 THEN '火'  WHEN 4 THEN '水'  WHEN 5 THEN '木'  WHEN 6 THEN '金'  WHEN 7 THEN '土' ELSE '' END"
'			xSql = xSql & ",CASE VM_配送店舗.納品日6 WHEN 1 THEN '日' WHEN 2 THEN '月'  WHEN 3 THEN '火'  WHEN 4 THEN '水'  WHEN 5 THEN '木'  WHEN 6 THEN '金'  WHEN 7 THEN '土' ELSE '' END"
'			xSql = xSql & ",CASE VM_配送店舗.納品日7 WHEN 1 THEN '日' WHEN 2 THEN '月'  WHEN 3 THEN '火'  WHEN 4 THEN '水'  WHEN 5 THEN '木'  WHEN 6 THEN '金'  WHEN 7 THEN '土' ELSE '' END"
'	end if
	xSql = xSql & ",TBL_ｵｰﾀﾞﾌﾞｯｸ.食材CD"
	xSql = xSql & ",TBL_食材.企業食材名称"
	
	select case cint(agintCodePrn)
	case 1	'規格
		xSql = xSql & ",TBL_食材.規格"
	case 2	'業者食材ｺｰﾄﾞ
		if Request("hidPhase")="" then
			xSql = xSql & "+CASE WHEN TBL_食材.規格 IS NULL OR TBL_食材.規格=''"
			xSql = xSql & " THEN '' ELSE ' 【' + TBL_食材.規格 + '】' END"
		end if
		xSql = xSql & ",TBL_食材.業者食材CD"
	case 3	'企業食材ｺｰﾄﾞ
		if Request("hidPhase")="" then
			xSql = xSql & "+CASE WHEN TBL_食材.規格 IS NULL OR TBL_食材.規格=''"
			xSql = xSql & " THEN '' ELSE ' 【' + TBL_食材.規格 + '】' END"
		end if
		xSql = xSql & ",TBL_食材.企業食材CD"
	end select
	
	xSql = xSql & ",M_単位.単位名称"
	xSql = xSql & ",TBL_食材.大分類CD"
	xSql = xSql & ",M_大分類.大分類名称"
	xSql = xSql & ",TBL_食材.中分類CD"
	if Request("hidPhase")="" then
		xSql = xSql & ",0" 
	else
		xSql = xSql & "," & Request("hidPhase")
	end if
	xSql = xSql & "," & Request("selTitleList")
	xSql = xSql & ",WK_ﾀｲﾄﾙ.ﾀｲﾄﾙ1"
	xSql = xSql & ",WK_ﾀｲﾄﾙ.ﾀｲﾄﾙ2"
	xSql = xSql & ",TBL_ｵｰﾀﾞﾌﾞｯｸ.優先順位"
	xSql = xSql & ",TBL_食材.取扱開始日"
	xSql = xSql & ",TBL_食材.取扱終了日"	
	
	'FROM句
	if cint(agintJyokenKbn)=1 then
	'業態選択(発注分類)
		xSql = xSql & " FROM (SELECT 業態CD KEYCD,* FROM M_業態ｵｰﾀﾞﾌﾞｯｸ"
		select case agstrPrcID
		case "0"			'通常
			xSql = xSql & "       WHERE 企業CD =" & xKigyo
			if ccur(apintTenpoCd)<>0 then
				xSql = xSql & " AND 業態CD =" & apstrTenpoCdCSV
			end if
		case "1","2" 'ｼﾞｰ、ｻﾞｰ
			xSql = xSql & "       WHERE 企業CD = " & xKigyo
			If apstrTenpoCdCSV <> "0" Then
				'店舗指定あり
				xSql = xSql & "        AND Convert(Numeric,  Right('0000000' + Convert(Varchar, 企業CD) ,8)"
				xSql = xSql & "                       + Right('000' + Convert(Varchar, 業態CD), 4) ) IN (" & apstrTenpoCdCSV & ")"
			End If
		case "3"	 'SVR
			xSql = xSql & "       WHERE Convert(Numeric,  Right('0000000' + Convert(Varchar, 企業CD) ,8)"
			xSql = xSql & "                       + Right('000' + Convert(Varchar, 業態CD), 4) ) IN (" & apstrTenpoCdCSV & ")"
		end select
		if cint(agstrSelHacchu)<>0 then
		'発注分類絞込み
			xSql = xSql & " AND 発注分類CD=" & agstrSelHacchu
		end if
		xSql = xSql & ") TBL_ｵｰﾀﾞﾌﾞｯｸ"
		xSql = xSql & " LEFT JOIN (SELECT 企業CD,業態CD KEYCD,企業食材CD,企業食材名称,大分類CD,中分類CD,配送部門CD"
		xSql = xSql & "           ,CASE WHEN 新仕入先開始日>'" & Left(apstrSysDate,10) & "' THEN 仕入先CD ELSE 新仕入先CD END 仕入先CD"
		xSql = xSql & "           ,CASE WHEN 新仕入先開始日>'" & Left(apstrSysDate,10) & "' THEN 業者食材CD ELSE 新業者食材CD END 業者食材CD"
		xSql = xSql & "           ,CASE WHEN 新仕入先開始日>'" & Left(apstrSysDate,10) & "' THEN 規格 ELSE 新規格 END 規格"
		xSql = xSql & "           ,CASE WHEN 新仕入先開始日>'" & Left(apstrSysDate,10) & "' THEN 発注単位 ELSE 新発注単位 END 発注単位"
		xSql = xSql & "           ,CASE WHEN 新仕入先開始日>'" & Left(apstrSysDate,10) & "' THEN 取扱開始日 ELSE 新取扱開始日 END 取扱開始日"
		xSql = xSql & "           ,CASE WHEN 新仕入先開始日>'" & Left(apstrSysDate,10) & "' THEN 取扱終了日 ELSE 新取扱終了日 END 取扱終了日"
		
	'---- add-sta (Rev 9.11.24) by y.ikematsu ----
		xSql = xSql & "           ,半製品区分"
	'---- add-end (Rev 9.11.24) by y.ikematsu ----
	
		xSql = xSql & "            FROM VM_企業業態食材 WHERE 企業CD =" & xKigyo & ") TBL_食材"
		xSql = xSql & "   ON TBL_ｵｰﾀﾞﾌﾞｯｸ.企業CD=TBL_食材.企業CD"
		xSql = xSql & "  AND TBL_ｵｰﾀﾞﾌﾞｯｸ.KEYCD=TBL_食材.KEYCD"
		xSql = xSql & "  AND TBL_ｵｰﾀﾞﾌﾞｯｸ.食材CD=TBL_食材.企業食材CD"
		select case agstrPrcID
		case "0"			'通常
			xSql = xSql & " LEFT JOIN (SELECT *,0 仕入先優先順位 FROM M_業態ｵｰﾀﾞﾌﾞｯｸ出力 WHERE 企業CD =" & xKigyo & " AND 業態CD =" & apstrTenpoCdCSV & ") M_業態ｵｰﾀﾞﾌﾞｯｸ出力"
		case "1","2" 'ｼﾞｰ、ｻﾞｰ
			xSql = xSql & " LEFT JOIN (SELECT *,0 仕入先優先順位 FROM M_業態ｵｰﾀﾞﾌﾞｯｸ出力 WHERE 企業CD =" & xKigyo
			If apstrTenpoCdCSV <> "0" Then
				'店舗指定あり
				xSql = xSql & "  AND Convert(Numeric,  Right('0000000' + Convert(Varchar, 企業CD) ,8)"
				xSql = xSql & "                       + Right('000' + Convert(Varchar, 業態CD), 4) ) IN (" & apstrTenpoCdCSV & ")) M_業態ｵｰﾀﾞﾌﾞｯｸ出力"
			Else
				xSql = xSql & "  AND 業態CD =" & apstrTenpoCdCSV & ") M_業態ｵｰﾀﾞﾌﾞｯｸ出力"
			End If
		case "3"	 'SVR
			xSql = xSql & " LEFT JOIN (SELECT *,0 仕入先優先順位 FROM M_業態ｵｰﾀﾞﾌﾞｯｸ出力 "
			xSql = xSql & "  WHERE Convert(Numeric,  Right('0000000' + Convert(Varchar, 企業CD) ,8)"
			xSql = xSql & "                       + Right('000' + Convert(Varchar, 業態CD), 4) ) IN (" & apstrTenpoCdCSV & ")) M_業態ｵｰﾀﾞﾌﾞｯｸ出力"
		end select
		xSql = xSql & "   ON TBL_食材.企業CD=M_業態ｵｰﾀﾞﾌﾞｯｸ出力.企業CD"
		xSql = xSql & "  AND TBL_食材.仕入先CD=M_業態ｵｰﾀﾞﾌﾞｯｸ出力.仕入先CD"
		xSql = xSql & " LEFT JOIN (SELECT *,'' 電話番号,'' FAX番号,業態名称 KEY名称 FROM M_業態) TBL_KEY"
		xSql = xSql & "   ON TBL_ｵｰﾀﾞﾌﾞｯｸ.企業CD=TBL_KEY.企業CD"
		xSql = xSql & "  AND TBL_ｵｰﾀﾞﾌﾞｯｸ.KEYCD=TBL_KEY.業態CD"
		xSql = xSql & " LEFT JOIN M_業態発注分類"
		xSql = xSql & "   ON TBL_ｵｰﾀﾞﾌﾞｯｸ.企業CD = M_業態発注分類.企業CD"
		xSql = xSql & "  AND TBL_ｵｰﾀﾞﾌﾞｯｸ.業態CD = M_業態発注分類.業態CD"
		xSql = xSql & "  AND TBL_ｵｰﾀﾞﾌﾞｯｸ.発注分類CD = M_業態発注分類.発注分類CD"
	else
	'店舗選択(発注分類)
		'ﾒｲﾝﾃｰﾌﾞﾙ
		xSql = xSql & " FROM (SELECT 店舗CD KEYCD,* FROM M_ｵｰﾀﾞﾌﾞｯｸ"
		select case agstrPrcID
		case "0"			'通常
			xSql = xSql & "       WHERE 企業CD =" & xKigyo
			if ccur(apintTenpoCd)<>0 then
				xSql = xSql & " AND 店舗CD =" & apstrTenpoCdCSV
			end if
		case "1","2" 'ｼﾞｰ、ｻﾞｰ
			xSql = xSql & "       WHERE 企業CD = " & xKigyo
			If apstrTenpoCdCSV <> "0" Then
				'店舗指定あり
				xSql = xSql & "        AND Convert(Numeric,  Right('0000000' + Convert(Varchar, 企業CD) ,8)"
				xSql = xSql & "                       + Right('000' + Convert(Varchar, 店舗CD), 4) ) IN (" & apstrTenpoCdCSV & ")"
			End If
		case "3"	 'SVR
			xSql = xSql & "       WHERE Convert(Numeric,  Right('0000000' + Convert(Varchar, 企業CD) ,8)"
			xSql = xSql & "                       + Right('000' + Convert(Varchar, 店舗CD), 4) ) IN (" & apstrTenpoCdCSV & ")"
		end select
		if cint(agstrSelHacchu)<>0 then
		'発注分類絞込み
			xSql = xSql & " AND 発注分類CD=" & agstrSelHacchu
		end if
		xSql = xSql & ") TBL_ｵｰﾀﾞﾌﾞｯｸ"
		'食材情報
		xSql = xSql & " LEFT JOIN (SELECT 企業CD,店舗CD KEYCD,企業食材CD,企業食材名称,大分類CD,中分類CD,配送部門CD"
		xSql = xSql & "           ,CASE WHEN 新仕入先開始日>'" & Left(apstrSysDate,10) & "' THEN 仕入先CD ELSE 新仕入先CD END 仕入先CD"
		xSql = xSql & "           ,CASE WHEN 新仕入先開始日>'" & Left(apstrSysDate,10) & "' THEN 業者食材CD ELSE 新業者食材CD END 業者食材CD"
		xSql = xSql & "           ,CASE WHEN 新仕入先開始日>'" & Left(apstrSysDate,10) & "' THEN 規格 ELSE 新規格 END 規格"
		'xSql = xSql & "           ,CASE WHEN 新仕入先開始日>'" & Left(apstrSysDate,10) & "' THEN 発注単位 ELSE 新発注単位 END 発注単位"
		xSql = xSql & "           ,CASE WHEN 配送部門CD = 0 THEN "
		xSql = xSql & "              CASE WHEN 新仕入先開始日>'" & Left(apstrSysDate,10) & "' THEN 発注単位 ELSE 新発注単位 END"
		xSql = xSql & "            ELSE 本部発注単位 END 発注単位"
		xSql = xSql & "           ,CASE WHEN 新仕入先開始日>'" & Left(apstrSysDate,10) & "' THEN 取扱開始日 ELSE 新取扱開始日 END 取扱開始日"
		xSql = xSql & "           ,CASE WHEN 新仕入先開始日>'" & Left(apstrSysDate,10) & "' THEN 取扱終了日 ELSE 新取扱終了日 END 取扱終了日"
		
	'---- add-sta (Rev 9.11.24) by y.ikematsu ----
		xSql = xSql & "           ,半製品区分"
	'---- add-end (Rev 9.11.24) by y.ikematsu ----
		
		select case agstrPrcID
		case "0"			'通常
			xSql = xSql & "            FROM VM_企業店舗食材 WHERE 企業CD =" & xKigyo
			if ccur(apintTenpoCd)<>0 then
				xSql = xSql & "            AND 店舗CD=" & apstrTenpoCdCSV
			end if
		case "1","2" 'ｼﾞｰ、ｻﾞｰ
			xSql = xSql & "            FROM VM_企業店舗食材 WHERE 企業CD =" & xKigyo
			If apstrTenpoCdCSV <> "0" Then
				'店舗指定あり
				xSql = xSql & "				AND Convert(Numeric,  Right('0000000' + Convert(Varchar, 企業CD) ,8)"
				xSql = xSql & "                       + Right('000' + Convert(Varchar, 店舗CD), 4) ) IN (" & apstrTenpoCdCSV & ")"
			End If
		case "3"	 'SVR
			xSql = xSql & "       FROM VM_企業店舗食材 WHERE Convert(Numeric,  Right('0000000' + Convert(Varchar, 企業CD) ,8)"
			xSql = xSql & "                       + Right('000' + Convert(Varchar, 店舗CD), 4) ) IN (" & apstrTenpoCdCSV & ")"
		end select
		xSql = xSql & ") TBL_食材"
		xSql = xSql & "   ON TBL_ｵｰﾀﾞﾌﾞｯｸ.企業CD=TBL_食材.企業CD"
		xSql = xSql & "  AND TBL_ｵｰﾀﾞﾌﾞｯｸ.KEYCD=TBL_食材.KEYCD"
		xSql = xSql & "  AND TBL_ｵｰﾀﾞﾌﾞｯｸ.食材CD=TBL_食材.企業食材CD"
		if cint(pKbn)=0 then
			if ccur(apintTenpoCd)=0 then
				xSql = xSql & " LEFT JOIN (SELECT 企業CD,店舗CD,仕入先CD,優先順位 仕入先優先順位 FROM M_店舗仕入先選択"
				xSql = xSql & " WHERE 企業CD =" & xKigyo
				xSql = xSql & ") WK_仕入先順位"
				xSql = xSql & "   ON TBL_食材.企業CD=WK_仕入先順位.企業CD"
				xSql = xSql & "  AND TBL_食材.KEYCD=WK_仕入先順位.店舗CD"
				xSql = xSql & "  AND TBL_食材.仕入先CD=WK_仕入先順位.仕入先CD"
				xSql = xSql & " LEFT JOIN (SELECT * FROM M_店舗仕入先選択"
			else
				xSql = xSql & " LEFT JOIN (SELECT *,優先順位 仕入先優先順位 FROM M_店舗仕入先選択"
			end if
			select case agstrPrcID
			case "0"		'通常
				xSql = xSql & " WHERE 企業CD =" & xKigyo
				xSql = xSql & " AND 店舗CD =" & apstrTenpoCdCSV
			case "1","2"	'ｼﾞｰ、ｻﾞｰ
				xSql = xSql & " WHERE 企業CD =" & xKigyo
				If apstrTenpoCdCSV <> "0" Then
					'店舗指定あり
					xSql = xSql & "  AND Convert(Numeric,  Right('0000000' + Convert(Varchar, 企業CD) ,8)"
					xSql = xSql & "                       + Right('000' + Convert(Varchar, 店舗CD), 4) ) IN (" & apstrTenpoCdCSV & ")"
				Else
					xSql = xSql & " AND 店舗CD =" & apstrTenpoCdCSV
				End If
			case "3"		'SVR
				xSql = xSql & " WHERE Convert(Numeric,  Right('0000000' + Convert(Varchar, 企業CD) ,8)"
				xSql = xSql & "                       + Right('000' + Convert(Varchar, 店舗CD), 4) ) IN (" & apstrTenpoCdCSV & ")"
			end select
			xSql = xSql & ") M_店舗仕入先選択"
			xSql = xSql & "   ON TBL_食材.企業CD=M_店舗仕入先選択.企業CD"
			xSql = xSql & "  AND TBL_食材.仕入先CD=M_店舗仕入先選択.仕入先CD"
		else
			select case agstrPrcID
			case "0"		'通常
				xSql = xSql & " LEFT JOIN (SELECT *,99999 仕入先優先順位 FROM M_配送ｵｰﾀﾞﾌﾞｯｸ指定 WHERE 企業CD =" & xKigyo
	'		if cint(apintTenpoCd)<>0 then
				xSql = xSql & " AND 店舗CD =" & apstrTenpoCdCSV
	'		end if
			case "1","2"	'ｼﾞｰ、ｻﾞｰ
				xSql = xSql & " LEFT JOIN (SELECT *,99999 仕入先優先順位 FROM M_配送ｵｰﾀﾞﾌﾞｯｸ指定 WHERE 企業CD =" & xKigyo
				If apstrTenpoCdCSV <> "0" Then
					'店舗指定あり
					xSql = xSql & "  AND Convert(Numeric,  Right('0000000' + Convert(Varchar, 企業CD) ,8)"
					xSql = xSql & "                       + Right('000' + Convert(Varchar, 店舗CD), 4) ) IN (" & apstrTenpoCdCSV & ")"
				Else
					xSql = xSql & "        AND 店舗CD =" & apstrTenpoCdCSV
				End If
			case "3"		'SVR
				xSql = xSql & " LEFT JOIN (SELECT *,99999 仕入先優先順位 FROM M_配送ｵｰﾀﾞﾌﾞｯｸ指定"
				xSql = xSql & "  WHERE Convert(Numeric,  Right('0000000' + Convert(Varchar, 企業CD) ,8)"
				xSql = xSql & "                       + Right('000' + Convert(Varchar, 店舗CD), 4) ) IN (" & apstrTenpoCdCSV & ")"
			end select
			xSql = xSql & ") M_店舗仕入先選択"
			xSql = xSql & "   ON TBL_食材.企業CD=M_店舗仕入先選択.企業CD"
'			xSql = xSql & "  AND TBL_食材.KEYCD=M_店舗仕入先選択.店舗CD"
			xSql = xSql & "  AND TBL_食材.配送部門CD=M_店舗仕入先選択.配送部門CD"
		end if
		xSql = xSql & " LEFT JOIN (SELECT *,店舗名称 KEY名称 FROM M_店舗) TBL_KEY"
		xSql = xSql & "   ON TBL_ｵｰﾀﾞﾌﾞｯｸ.企業CD=TBL_KEY.企業CD"
		xSql = xSql & "  AND TBL_ｵｰﾀﾞﾌﾞｯｸ.KEYCD=TBL_KEY.店舗CD"
'		xSql = xSql & " LEFT JOIN VM_配送店舗"
'		xSql = xSql & "   ON TBL_食材.企業CD=VM_配送店舗.企業CD"
'		xSql = xSql & "  AND TBL_食材.KEYCD=VM_配送店舗.店舗CD"
'		xSql = xSql & "  AND TBL_食材.仕入先CD=VM_配送店舗.仕入先CD"
		xSql = xSql & " LEFT JOIN M_発注分類"
		xSql = xSql & "   ON TBL_ｵｰﾀﾞﾌﾞｯｸ.企業CD = M_発注分類.企業CD"
		xSql = xSql & "  AND TBL_ｵｰﾀﾞﾌﾞｯｸ.店舗CD = M_発注分類.店舗CD"
		xSql = xSql & "  AND TBL_ｵｰﾀﾞﾌﾞｯｸ.発注分類CD = M_発注分類.発注分類CD"
		xSql = xSql & " LEFT JOIN (SELECT 企業CD,店舗CD 配送部門CD,店舗名称 配送部門名 FROM M_店舗 WHERE 店舗区分=2 AND 企業CD =" & xKigyo & ") WK_配送"
		xSql = xSql & "   ON TBL_食材.企業CD=WK_配送.企業CD"
		xSql = xSql & "  AND TBL_食材.配送部門CD=WK_配送.配送部門CD"

	end if
	
	xSql = xSql & " LEFT JOIN M_企業仕入先"
	xSql = xSql & "   ON TBL_食材.企業CD=M_企業仕入先.企業CD"
	xSql = xSql & "  AND TBL_食材.仕入先CD=M_企業仕入先.仕入先CD"
	xSql = xSql & " LEFT JOIN M_大分類"
	xSql = xSql & "   ON TBL_食材.企業CD=M_大分類.企業CD"
	xSql = xSql & "  AND TBL_食材.大分類CD=M_大分類.大分類CD"
	xSql = xSql & " LEFT JOIN M_単位"
	xSql = xSql & "   ON TBL_食材.発注単位=M_単位.単位CD"
	xSql = xSql & " LEFT JOIN M_企業"
	xSql = xSql & "   ON TBL_ｵｰﾀﾞﾌﾞｯｸ.企業CD = M_企業.企業CD"
	xSql = xSql & " LEFT JOIN M_企業修正"
	xSql = xSql & "   ON TBL_ｵｰﾀﾞﾌﾞｯｸ.企業CD = M_企業修正.企業CD"
	xSql = xSql & " LEFT JOIN (SELECT * FROM M_ｵｰﾀﾞﾌﾞｯｸﾀｲﾄﾙ WHERE 企業CD In (" & xKigyo & ") AND ﾀｲﾄﾙCD=" & request("selTitleList") & ") WK_ﾀｲﾄﾙ"
	xSql = xSql & "   ON TBL_ｵｰﾀﾞﾌﾞｯｸ.企業CD=WK_ﾀｲﾄﾙ.企業CD"
'---- add-sta (Rev 9.11.24) by y.ikematsu ----
	if cint(agintJyokenKbn)=1 then
	'業態選択(発注分類)
		'xSql = xSql & " LEFT JOIN M_店舗詳細 ON TBL_ｵｰﾀﾞﾌﾞｯｸ.企業CD = M_店舗詳細.企業CD AND TBL_ｵｰﾀﾞﾌﾞｯｸ.KEYCD = M_店舗詳細.店舗CD"	
	else
		xSql = xSql & " LEFT JOIN M_店舗詳細 ON TBL_ｵｰﾀﾞﾌﾞｯｸ.企業CD = M_店舗詳細.企業CD AND TBL_ｵｰﾀﾞﾌﾞｯｸ.KEYCD = M_店舗詳細.店舗CD"	
	end if
'---- add-end (Rev 9.11.24) by y.ikematsu ----
	
	'WHERE句
	xSql = xSql & " WHERE"
	if agintComType = CON_SIIRE then 
	'仕入先起動
		xSql = xSql & " TBL_食材.仕入先CD In(" & apintKigyoCd & ")"
		xSql = xSql & " AND TBL_食材.企業CD =" & xKigyo
		if cint(agintJyokenKbn)=2 then
			xSql = xSql & " AND TBL_食材.配送部門CD=0"
		end if
	else
	'企業起動
		xSql = xSql & " TBL_食材.企業CD =" & xKigyo
'		if cint(agintJyokenKbn)=2 then
'			xSql = xSql & " AND TBL_食材.配送部門CD=0"
'		end if
		if cint(agintJyokenKbn)=2 then
			if cint(pKbn)=0 then
				xSql = xSql & " AND TBL_食材.配送部門CD=0"
			else
				xSql = xSql & " AND TBL_食材.配送部門CD<>0"
			end if
		end if
	end if

	xSql = xSql & " AND OB表出力有無=1"

	if cint(agstrSelHacchu)<>0 then
	'発注分類絞込み
		xSql = xSql & " AND TBL_ｵｰﾀﾞﾌﾞｯｸ.発注分類CD=" & agstrSelHacchu
	end if
	xSql = xSql & " AND 取扱終了日>='" & Left(apstrSysDate,10) & "'"
	
'---- add-sta (Rev 9.11.24) by y.ikematsu ----
if cint(agintJyokenKbn)=1 then
else
	xSql = xSql & " AND (CASE WHEN M_店舗詳細.aspitデータ終了日付<>'9999/99/99' "
	xSql = xSql & " THEN CONVERT(VARCHAR,DATEADD(MONTH,M_企業修正.終了店舗表示期間,M_店舗詳細.aspitデータ終了日付),111) "
	xSql = xSql & " ELSE '9999/99/99' END)>='" & xstrDateG_F & "' "
end if
	
	'半製品を表示しない
	xSql = xSql & " AND TBL_食材.半製品区分 <> 1 "
'---- add-end (Rev 9.11.24) by y.ikematsu ----

	xCnt=0
	objConn.commandTimeOut=120
	objConn.execute xSql,xCnt

	if err.number<>0 then
		Call csOutputLogTxt(err.number, "afCreateWk(crw.asp):" & err.Description & "【SQL】" & xSql, "Error","gmr270")
		call asDispHTML(99)
		exit function
	end if	
	
	'ワークにデータがなかったら「該当データなし」のメッセージ
	if clng(xCnt)=0 then
		apAllCnt=apAllCnt+1
		'①afCreateWk()呼び出し2回目 or ②検索条件"業態" or ③仕入先でのログイン 
		'afCreateWk()は通常2回callされるが②③の場合1回しかcallされないので、1回目で対象となる
		if clng(apAllCnt)=2 or cint(agintJyokenKbn)=1 or agintComType = CON_SIIRE then
			call asDispHTML(1)
			exit function
		end if
	end if	
	

	afCreateWk=true

end function
%>

<%
Function cfGetRptDispConfKigyo(vKigyoCd, vTenpoCd, vUserKbn, vFlgConnectDB)
'*******************************************************************************************************************
'*  関数名　　: Sub cfGetRptDispConfKigyo()
'*  版数　　　: 001
'*  機能概要　: 帳票表示設定を取得し、企業Lを更新する
'*  引数　　　: vKigyoCd            : 企業CD
'*			  : vTenpoCd            : 店舗CD
'*			  : vUserKbn            : 利用者区分
'*			  : vFlgConnectDB       : DB接続ﾌﾗｸﾞ(True:接続する、接続しない)
'*  戻り値　　: なし
'*  備考　　　:
'*  更新履歴　: 2010/03/22 Rev10.3.22 新規作成 by 宮本
'*******************************************************************************************************************
	Dim xSql
	Dim xSql2
	Dim xCnt
	Dim xDataCnt
	Dim xDataTbl()
	Dim xblnZeeTenpo
	Dim xblnZarTenpo
	Dim xNull
	Dim xKigyoL_NM
	Dim xKigyoR_NM
	Dim xTableName1
	Dim xTableName2
	Dim xItemKigyoL_CD	
	Dim xItemKigyoL_NM	
	Dim xItemKigyoR_Disp	

	cfGetRptDispConfKigyo = False
	
On Error Resume Next
	xTableName1 = "WK_TBL"
	xTableName2 = "WK_TBL2"
	xNull = "NULL"
	'ﾃﾞﾌｫﾙﾄ値をｾｯﾄ
	xblnZeeTenpo = False
	xblnZarTenpo = False
	xItemKigyoL_CD  = "WK_企業_L.企業CD"
	xItemKigyoL_NM  = "WK_企業_L.企業略称"
	xKigyoL_NM = "WK_企業_L.企業略称"
	xItemKigyoR_Disp = xNull
	
	'SQL作成
	xSql = ""
	xSql = xSql & "SELECT 表示ﾌﾗｸﾞL"
	xSql = xSql & "     , 表示名称区分L"
	xSql = xSql & "  FROM (SELECT M_帳票表示設定.*"
	xSql = xSql & "          FROM M_帳票表示設定 WITH(NOLOCK)"
	xSql = xSql & "         WHERE EXISTS"
	xSql = xSql & "               (SELECT *"
	xSql = xSql & "                  FROM M_帳票表示設定 WK_TBL WITH(NOLOCK) "
	xSql = xSql & "                 WHERE M_帳票表示設定.企業CD     = WK_TBL.企業CD"
	xSql = xSql & "                   AND (   WK_TBL.店舗CD = " & vTenpoCd
	xSql = xSql & "                        OR WK_TBL.店舗CD = 0"
	xSql = xSql & "                       )"
	xSql = xSql & "                HAVING M_帳票表示設定.店舗CD = MAX(WK_TBL.店舗CD)"
	xSql = xSql & "               )"
	xSql = xSql & "       ) M_帳票表示設定"
	xSql = xSql & " WHERE 企業CD = " & vKigyoCd
	xSql = xSql & "   AND (   店舗CD = 0"
	xSql = xSql & "        OR 店舗CD = " & vTenpoCd
	xSql = xSql & "       )"
	'SQL実行
	Select Case cfMkArraySearchData(xSql, xDataCnt, xDataTbl, vFlgConnectDB)
		Case SQL_NG
			Exit Function
		Case SQL_SUCCESS
			If (xItemKigyoL_CD <> xNull) Then
				If (CInt(Trim(xDataTbl(0, 0))) = 0) Then
					xItemKigyoL_CD = xNull
					xItemKigyoL_NM = xNull
				Else
					If Trim(xDataTbl(1, 0)) = "0" Then
						xItemKigyoL_NM = "WK_企業_L.企業名称"
						xKigyoL_NM = "WK_企業_L.企業名称"
					End If
				End If
			End If
	End Select
		
	'結合SQLの作成
	xSql = ""
	xSql = xSql & " INNER JOIN"
	xSql = xSql & "       M_店舗 WK_店舗"
	xSql = xSql & "    ON " & xTableName1 & ".企業CD = WK_店舗.企業CD"
	'              左側表示企業情報の取得JOIN
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       M_企業 WK_企業_L"
	If vUserKbn <> "4" Then
		xSql = xSql & "    ON WK_店舗.企業CD = WK_企業_L.企業CD"
	Else
		'店舗ﾕｰｻﾞの場合
		If xblnZeeTenpo Then
			xSql = xSql & "    ON CASE WHEN WK_店舗.真FC区分 = 0"
			xSql = xSql & "            THEN WK_店舗.企業CD"
			xSql = xSql & "            ELSE WK_店舗.FCｵｰﾅｰ企業CD"
			xSql = xSql & "        END = WK_企業_L.企業CD"
		Else
			xSql = xSql & "    ON WK_店舗.企業CD = WK_企業_L.企業CD"
		End If
	End If
	
	xSql = xSql & "   Where " & xTableName1 & ".SESSIONID = '" & apstrSessionID & "'"
	xSql = xSql & "   and " & xTableName1 & ".作成日時  = '" & apstrSysDate & "'"
	xSql = xSql & "   group by 	 SESSIONID, 作成日時 "

	xSql2 = ""	
	xSql2 = xSql2 & "UPDATE SVM_ｵｰﾀﾞｰﾌﾞｯｸ作成 set "
	xSql2 = xSql2 & " 企業CDL=WK_企業CDL"
	xSql2 = xSql2 & ",企業名称L=WK_企業名称L"
		
	xSql2 = xSql2 & " FROM ("
	xSql2 = xSql2 & " select SESSIONID,作成日時,WK_TBL.企業CD"
	xSql2 = xSql2 & "," & xItemKigyoL_CD & " WK_企業CDL"

	xSql2 = xSql2 & "," & xItemKigyoL_NM & " WK_企業名称L"
	xSql2 = xSql2 & " from SVM_ｵｰﾀﾞｰﾌﾞｯｸ作成 " & xTableName1 & " "
	xSql2 = xSql2 & xSql
		
	xSql2 = xSql2 & " 	," & xTableName1 & ".企業CD "
	xSql2 = xSql2 & " 	,WK_企業_L.企業CD " 
	if xItemKigyoL_NM <> xNull then
		xSql2 = xSql2 & " 	," & xKigyoL_NM
	end if
		
	xSql2 = xSql2 & ") " & xTableName2 & " "

	xSql2 = xSql2 & " WHERE " & xTableName2 & ".SESSIONID=SVM_ｵｰﾀﾞｰﾌﾞｯｸ作成.SESSIONID"
	xSql2 = xSql2 & "   and " & xTableName2 & ".作成日時= SVM_ｵｰﾀﾞｰﾌﾞｯｸ作成.作成日時"
	xSql2 = xSql2 & "   and " & xTableName2 & ".企業CD=SVM_ｵｰﾀﾞｰﾌﾞｯｸ作成.企業CD"
	xSql2 = xSql2 & "   and SVM_ｵｰﾀﾞｰﾌﾞｯｸ作成.SESSIONID = '" & apstrSessionID & "'"
	xSql2 = xSql2 & "   and SVM_ｵｰﾀﾞｰﾌﾞｯｸ作成.作成日時  = '" & apstrSysDate & "'"
		
	objConn.execute xSql2,xCnt
					
	if err<>0 then
		call csOutputLogTxt(err.number, "cfGetRptDispConfKigyo(crw.asp):" & err.Description & "【SQL】" & xSql, "Error","gmr270")
		call asDispHTML(2)
		exit function
	end if
	
	'正常終了
	cfGetRptDispConfKigyo = True
End Function
%>

<%
Sub asDispHTML(pErr)
'************************************************************************
'*  関数名　　: Sub asDispHTML() 
'*  版数　　　: 001
'*  機能概要　: 検索データ無し時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/01/10 Ver 001 版数を001とする  by 大谷
'************************************************************************
'HTML作成
Dim xMsg

	select case cint(pErr)
	case 1
		xMsg="該当データがありませんでした"
	case 2
		xMsg = "データベースエラー(管理者に問い合わせてください)"
	case else
		xMsg="オーダブックの作成に失敗しました"
	end select

'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_F()
	call csClsPGSTATUS()
'☆☆☆　Satus表示　☆☆☆☆


%>
<body onload="ajButtonOn();">
	
	<table width="100%" height="100%">
	<TR align="center" ><TD align=center>
		<strong><font color="red"><%=xMsg%></font></strong>
		<p>
	<form target="RptFrame">
		<input type="button" value="閉じる" style="HEIGHT: 25px; WIDTH: 80px" id="button1" name="button1" onclick="asCloseWin();">
	</form>
	</TD></TR>
	</TABLE>
</body>
</html>
<%
end sub
%>

<%
function afGetHiduke()
'************************************************************************
'*  関数名　　: function afGetHiduke() 
'*  版数　　　: 001
'*  機能概要　: 決算日取得
'*  引数　　　: 無し
'*  戻り値　　: 決算月度
'*  備考　　　:
'*  更新履歴　: 2009/11/20 Rev.9.11.20 新規作成 by 池松
'************************************************************************
	Dim xSql				    'SQL文字列
	Dim apintKensu				'件数
	Dim apstrData()				'決算ﾃﾞｰﾀ
	Dim xintGetudoFlg
	Dim xstrKessanM
	Dim xstrKessanD
	Dim xstrGetudo
	Dim xstrSysDate
	Dim xstrDateG_T
	Dim xstrDateG_F
	
	Dim xResult
	Dim xKigyoCd
	
	'起動状態により、企業CDを設定
	if agintComType = CON_SIIRE then 
		'仕入先起動
		xKigyoCd = Request("selKigyoList")
	else
		'企業起動
		xKigyoCd = apintKigyoCd
	end if
	
	'ｼｽﾃﾑ日付取得(yyyy/mm/dd)
	xstrSysDate=left(cfSetDatetime(),10)
	'決算月・決算日を抽出
	xSql = " SELECT 決算月,決算日,年度ﾌﾗｸﾞ,月度ﾌﾗｸﾞ FROM M_企業" & _
		   " WHERE 企業CD=" & xKigyoCd
	xResult = cfMkArraySearchData(xSql,apintKensu,apstrData,False)
	
	Select Case xResult
	case SQL_NG
	'ｴﾗｰ
		call csOutputLogTxt(err.number, "afGetHiduke(crw.asp):" & err.Description & "【SQL】" & xSql, "Error","gmr270")
		call asDispHTML(2)
		exit function
	case SQL_DATA_NONE
	'検索ﾃﾞｰﾀ無し
		call asDispHTML(1)
		exit function
	case SQL_SUCCESS
	end select

	'月度ﾌﾗｸﾞ
	xintGetudoFlg = apstrData(3,0)
	
	'月・日の累計期間を算出するときに比較する
	xstrKessanM = right("00" & clng(apstrData(0,0)),2)
	xstrKessanD = right("00" & clng(apstrData(1,0)),2)
	
	'月度を検索
	call csGetGetudo(format(xstrSysDate,"yyyy/mm/dd"),xstrKessanD,xintGetudoFlg,xstrGetudo)
	call csGetGetudoDate(xstrGetudo,xstrKessanD,xintGetudoFlg,xstrDateG_F,xstrDateG_T)

	afGetHiduke = xstrDateG_F

End function
%>
