<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp"-->

<%
'************************************************************************
'*  ファイル名      : meisai.asp
'*  機能概要        : オーダブックマスタの明細画面を作成
'*  備考            :
'*  更新履歴        : 2000/12/01 Ver 001 版数を001とする  by 大谷
'*                  : 2001/04/17 Ver 002 METAﾀｸﾞの位置変更　by 林田
'*                  : 2001/11/19 Ver 003 検索条件追加＆仕入先起動対応  by 宮城
'*                  : 2003/12/15 Ver 004 食材コード・食材名検索機能追加  by toho大森
'*                  : 2003/12/24 Ver 005 終売日表示対応  by toho大森
'*                  : 2006/10/26 Ver 6.10.26 検索条件に取扱終了食材表示追加 by T.Yoshimura
'*                  : 2009/12/16 Rev 9.11.20 バグ対応(検索結果に半製品を表示しない) by 池松
'*                  : Rev 12.7.24 店舗の更新制御（削除のみ許可）をできる機能追加対応  by tamura
'*                  : Rev 13.5.07 未承認食材のオーダーブック登録対応(仕入先起動時)  by sato
'*								  オーダーブック自動生成対応 by sato
'*                  : Rev 22.1.4 No.265 ASPIT売上・在庫棚卸・損益機能のマルチブラウザ対応（優先度：中）（s-1126） by 井上
'************************************************************************
'Const CON_DEBUG="Debug"
Const CON_DEBUG=""

%>

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = Master_StyleSheet %>">
<title>オーダブックマスタ</title>
<script Language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
	history.forward();
//-->
</script>
</head>

<SCRIPT Language="JavaScript">
<!--
function afBtnSet()
{
	if (frmMeisai.hidBtnMode.value == "選択分"){
		//選択分 → 未選択分
		frmMeisai.hidPhase.value=2;
		frmMeisai.hidBtnMode.value="未選択分";
	}else{
		//未選択分 → 選択分
		frmMeisai.hidPhase.value=5;
		frmMeisai.hidBtnMode.value="選択分";
	}
	
	frmMeisai.hidKensakuHoukou.value=0;
	frmMeisai.hidRcdNumber.value=0;
	frmMeisai.submit();
}

function afUpdateMsg()
{
	if (confirm("更新しますか？")==false){
		return false;
	}else{
		frmMeisai.hidUpFlg.value=2;
		parent.fraKensaku.document.frmKensaku.hidUpFlg.value=0;
	}
	parent.fraCommand.imgKoushin.setAttribute("disabled", true);
	parent.fraCommand.imgKoushin.src="../images/koushin_disable.gif";
	frmMeisai.submit();
}

//検索実行後のコマンド画面の変更処理(検索データ有り)
function CommandRedrawOK()
{
	parent.fraCommand.location.href="command.asp?hidCommandPhase=1";
}
//検索実行後のコマンド画面の変更処理(検索データ無し)
function CommandRedrawNone()
{
	parent.fraCommand.location.href="command.asp";
}

//明細の全選択・全選択解除処理
function afSetMeisaiCheck(pFlg)
{

	if (Number(document.frmMeisai.hidMeisaiCnt.value) == 0) {
		document.frmMeisai.chkSentaku0.checked = pFlg;
	}else{
		for (jIdx = 0; jIdx < Number(document.frmMeisai.hidMeisaiCnt.value) + 1; jIdx++){
			document.frmMeisai.chkSentaku[jIdx].checked = pFlg;
		}	
	}
	
	setChanged();
}

-->
</SCRIPT>

<%
Const IDX_WORK_SESSIONID  = 0	'SESSIONID
Const IDX_WORK_CREATEDATE = 1	'作成日時
Const IDX_WORK_KIGYOCD    = 2	'企業CD
Const IDX_WORK_TENPOCD    = 3	'店舗CD
Const IDX_WORK_HBUNRUICD  = 4	'発注分類CD
Const IDX_WORK_SHOKUZAICD = 5	'食材CD
Const IDX_WORK_SHOKUZAINM = 6	'食材名称
Const IDX_WORK_YUSENJUNI  = 7	'優先順位
Const IDX_WORK_NEWYUSEN   = 8	'新優先順位
Const IDX_WORK_DBUNRUICD  = 9	'大分類CD
Const IDX_WORK_DBUNRUINM  = 10	'大分類名称
Const IDX_WORK_KIKAKU     = 11	'規格
Const IDX_WORK_SENTAKU    = 12	'選択
Const IDX_WORK_SHIIRECD   = 13	'仕入先CD
Const IDX_WORK_SHIIRENM   = 14	'仕入先名称
Const IDX_WORK_STARTDATE  = 15	'取扱開始日
Const IDX_WORK_ENDDATE    = 16	'取扱終了日

Dim agvalTblData()		'検索結果データ
Dim agintRcdNum			'レコードナンバー
Dim agintRcdCnt			'検索データ総数
Dim agintResultFlg      '検索結果フラグ
Dim agstrKensakuNm		'検索条件名称
Dim agstrSQL			'SQL文
Dim agstrWhere			'Where句
Dim agRecCnt

Dim agintKensakuHoko	'検索方向
Dim agstrMeisaiData		'明細データ
Dim agintI				'ﾙｰﾌﾟｶｳﾝﾀ

Dim aglngKigyoCd		'企業CD
Dim aglngTenpoCd		'店舗CD OR 業態CD
Dim agstrUserId			'ﾕｰｻﾞｰID
	
Dim agintHyojiKensu		'表示件数
Dim agintHacchu			'発注分類
Dim agintDaibunrui		'大分類CD
Dim agintShiiresaki		'仕入先CD
Dim agintShokuzaiCD_F	'食材CD：開始 → 追加
Dim agintShokuzaiCD_T	'食材CD：終了 → 追加
Dim agintShokuzaiNM		'食材名 → 追加
Dim agintPhase			'フェイズ（0:検索 1:選択のみ表示 2:選択分 3:全件 4：未選択のみ表示 5：未選択）
	
Dim agstrSysDate		'システム日付
Dim agstrSessionID		'セッションID
Dim agintTenpoKbn		'店舗区分
Dim agintBtnAllFlg		'全件ボタンフラグ	

'2001/11/19	追加 MIYAGI
Dim	agintKidou			'起動元判断フラグ (0:企業 1:仕入先)
Dim agintJyouken		'検索条件 (0:店舗 1:業態)
Dim agintDispExpire		'終了分表示フラグ (0:取扱中のみ表示 1:全て表示 2:終了分のみ表示)
Dim agstrTaisyoDate		'対象日付(新規登録日)
Dim agintHaisoKbn	
Dim agintHattyubunruiDelTenpoFlg '発注分類店舗削除フラグ

'2013/5/7 add sato
Dim agintShoninFlg		'企業未承認フラグ(0:含まない 1:含む)


	'メイン
	call Main
	'データベース接続解除
	Call cfCloseDatabase

Sub Main()
'************************************************************************
'*  関数名      : Sub Main()
'*  版数        : 001
'*  機能概要    : メイン処理
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴    : 2000/12/01 Ver 001 版数を001とする  by 大谷
'*              : 2001/11/19 Ver 002 検索条件追加＆仕入先起動対応  by 宮城
'*          	: Rev 12.7.24 店舗の更新制御（削除のみ許可）をできる機能追加対応  by tamura
'************************************************************************
	
	'セッションチェック
	if not cfSessionChk then exit sub
	
	'ﾃﾞﾊﾞｯｸﾞ
	call csOutputLogTxt(err.number, "処理開始", CON_DEBUG,"gmf260")

	'DB接続
	call cfConnectDatabase	
	'ﾃﾞﾊﾞｯｸﾞ
	call csOutputLogTxt(err.number, "DB接続:" & err.Description, CON_DEBUG,"gmf260")
	'--------------------------追加変更 2001/11/19 miyagi --------------------------
	agstrTaisyoDate = request("Taisyo_Year") & "/" & right("00" & cstr(request("Taisyo_Month")),2) & "/" & right("00" & cstr(request("Taisyo_Day")),2) & " " & "00:00:00"
	agintKidou = request("hidKidou")							'起動元判断フラグ
	agintJyouken = request("rdoJyoken")							'検索条件
	agintDispExpire = request("rdoDispExpire")					'終了分表示フラグ
	If agintDispExpire = "1" Then
		agintDispExpire = 1
	ElseIf agintDispExpire = "2" Then
		agintDispExpire = 2
	Else
		agintDispExpire = 0
	End If
	
	if request("hidKidou") = 1 then								'--仕入先起動--
		aglngKigyoCd = request("selKigyoList")					'企業CD
		agintShiiresaki = Request("hidKigyoCd")					'仕入先CD
		agintTenpoKbn = 0
		agintHaisoKbn=0
		agintShoninFlg = Request("rdoShonin")					'企業未承認フラグ
		'ﾃﾞﾊﾞｯｸﾞ
		call csOutputLogTxt(err.number, "仕入先起動", CON_DEBUG,"gmf260")
		
	else														'--企業起動--
		agintTenpoKbn = Request("hidTenpoKbn")					'店舗区分
		aglngKigyoCd = Request("hidKigyoCd")					'企業コード
		agintShiiresaki	= afNoSelectSet(Request("selShiire"))	'仕入先コード
		if left(agintShiiresaki,1)="h" then
			agintHaisoKbn=1
			agintShiiresaki=mid(agintShiiresaki,2)
		else
			agintHaisoKbn=0
		end if
		agintShoninFlg = 0										'企業未承認フラグ(企業起動時は0固定)
		'ﾃﾞﾊﾞｯｸﾞ
		call csOutputLogTxt(err.number, "企業起動" & err.Description, CON_DEBUG,"gmf260")
		
	end if
	'---------------------------------- end -------------------------------------
	
'	if trim(Request("txtShokuzaiCD_F")) = "" then
'		agintShokuzaiCD_F  = "0"									'食材CD：開始 → 追加
'	else
		agintShokuzaiCD_F  = trim(Request("txtShokuzaiCD_F")) 		'食材CD：開始 → 追加
'	end if
'	if trim(Request("txtShokuzaiCD_T")) = "" then
'		agintShokuzaiCD_T  = "0"									'食材CD：終了 → 追加
'	else
		agintShokuzaiCD_T  = trim(Request("txtShokuzaiCD_T"))		'食材CD：終了 → 追加
'	end if
	agintShokuzaiNM  = trim(Request("txtShokuzaiNM"))				'食材名： → 追加
	
	If agintJyouken = "1" Then
		aglngTenpoCd = Request("selGyotaiCd")					'店舗コードor業態CD
	Else
		aglngTenpoCd = Request("selTenpoCd")					'店舗コードor業態CD
	End If
	agstrUserId  = Request("hidUserId")						'ﾕｰｻﾞｰID
	
	agintHyojiKensu = Request("selKensu")					'表示件数
	agintHacchu		= afNoSelectSet(Request("selHacchu"))	'発注分類 
	agintDaibunrui  = Request("selDaibunrui")				'大分類コード
	if agintDaibunrui="NOSELECT" then
		agintDaibunrui = 0
	end if
	
	agintKensakuHoko = Request("hidKensakuHoukou")			'検索方向
	agintPhase		= Request("hidPhase")					'フェイズ(0:検索 1:選択のみ表示 2:選択分 3:全件 4：未選択のみ 5：未選択)
	agintRcdNum		= cint(Request("hidRcdNumber"))

	agstrSessionID	= Request("hidSessionID")				'セッションID
	agstrSysDate	= Request("hidSysDate")					'作成日付
	agintBtnAllFlg  = Request("hidBtnAllFlg")				'全件ボタンフラグ
	
	
	'最初だけワークにデータ作成
'	if (agintKensakuHoko = "0") and ((agintPhase <= "1") or (agintPhase = "4")) then
'		if not (afCreateWkData()) then 	exit sub
'	end if
	
	if Request("hidFirstFlg") = "0" then
	'最初のみ処理	
		'発注分類店舗削除対象判断（店舗ログイン時）
		agintHattyubunruiDelTenpoFlg = 0
		If CStr(Session("wk_ComType"))<>CStr(CON_SIIRE) and agintTenpoKbn = "0" Then
			If afHattyubunruiTenpoDelTaisyo = False Then
				Exit sub
			End If
		end if
		'WK作成
		if not (afCreateWkData()) then 	exit sub
		agintBtnAllFlg  = Request("hidPhase")				'全件ボタンフラグ
	end if
	
	select case Request("hidUpFlg")
	'◆初期表示・前へ、次へボタンで更新なし
	case "0"
		'ﾃﾞﾊﾞｯｸﾞ
		call csOutputLogTxt(err.number, "データ取得:afGetData", CON_DEBUG,"gmf260")
		'明細表示
		call afGetData

	
	'◆前へ・次へボタンで更新あり	
	case "1"
		'ﾃﾞﾊﾞｯｸﾞ
		call csOutputLogTxt(err.number, "WKデータ更新:afWkUpdate", CON_DEBUG,"gmf260")
		'①WKデータ更新
		if not (afWkUpdate()) then exit sub
		'②明細表示
		call afGetData
		
	
	'◆更新ボタン
	case "2"
		'ﾃﾞﾊﾞｯｸﾞ
		call csOutputLogTxt(err.number, "WKデータ更新:afWkUpdate", CON_DEBUG,"gmf260")
		'①WKデータ更新
		if not (afWkUpdate()) then exit sub
		'ﾃﾞﾊﾞｯｸﾞ
		call csOutputLogTxt(err.number, "データ更新:afUpdate", CON_DEBUG,"gmf260")
		'②マスタにデータ更新
		if not (afUpdate()) then exit sub
		'③更新終了のHTML表示
		call asMsgHTML("更新が終了しました","")

	
	'◆更新後、検索実行
	case "3"
		'ﾃﾞﾊﾞｯｸﾞ
		call csOutputLogTxt(err.number, "WKデータ更新:afWkUpdate", CON_DEBUG,"gmf260")
		'①WKデータ更新
		if not (afWkUpdate()) then exit sub
		'ﾃﾞﾊﾞｯｸﾞ
		call csOutputLogTxt(err.number, "データ更新:afUpdate", CON_DEBUG,"gmf260")
		'②マスタにデータ更新
		if not (afUpdate()) then exit sub
		'③検索実行
		call asMsgHTML("","")

	end select

	
end sub


Sub asEditHTML()
'************************************************************************
'*  関数名      : Sub asEditHTML()
'*  版数        : 001
'*  機能概要    : 明細表示HTML文作成
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴    : 2000/12/01 Ver 001 版数を001とする  by 大谷
'*              : 2001/12/12 Ver 002 版数を002とする ページスキップ追加 by 宮城
'*              : 2003/12/24 Ver 003 終売日表示対応  by toho大森
'*              : Rev 11.6.28 次へ前へﾎﾞﾀﾝの修正 by 神田
'*          	: Rev 13.5.10 全選択、全選択解除ボタン追加  by sato
'************************************************************************
Dim xstrSystemDate		'システム年月日
Dim xstrOnloadAction	'ロード時処理
Dim xPage				'現在ページ
Dim xPageMax			'総ページ数
Dim xVisibleBtnPrev		'前のデータ可視スタイル
Dim xVisibleBtnNext		'前のデータ可視スタイル
Dim xIdx				'一時INDEX
Dim xBgColor
Dim xShokuzaiNm
Dim xSentakuName
Dim xSentakuChecked
Dim xYusenName
Dim xYusenValue
	'システム年月日
	xstrSystemDate = Format(now,"yyyy/mm/dd")
	'ロード時処理
	If agRecCnt=-1 Then
		xstrOnloadAction = "CommandRedrawOK();"
	Else
		xstrOnloadAction = "CommandRedrawOK();frmMeisai.chkSentaku0.focus();"
	End If
	' 現在ページ
	xPage = agintRcdNum/CInt(agintHyojiKensu)+1
	' 総ページ数
	xPageMax = (agintRcdCnt + CInt(agintHyojiKensu) - 1) \ CInt(agintHyojiKensu)
	
	'前へと両方の時のみvisibleに　Rev 11.6.28
'	If agintResultFlg=BUTTON_NEXT Or agintResultFlg=BUTTON_NONE Then
'		xVisibleBtnPrev = "hidden"
'	Else
'		xVisibleBtnPrev = "visible"
'	End If
	If agintResultFlg=BUTTON_BACK Or agintResultFlg=BUTTON_BOTH Then
		xVisibleBtnPrev = "visible"
	Else
		xVisibleBtnPrev = "hidden"
	End If
	'次へと両方の時のみvisibleに　Rev 11.6.28
'	If agintResultFlg=BUTTON_BACK Or agintResultFlg=BUTTON_NONE Then
'		xVisibleBtnNext = "hidden"
'	Else
'		xVisibleBtnNext = "visible"
'	End If
	If agintResultFlg=BUTTON_NEXT Or agintResultFlg=BUTTON_BOTH Then
		xVisibleBtnNext = "visible"
	Else
		xVisibleBtnNext = "hidden"
	End If
	
	'ﾃﾞﾊﾞｯｸﾞ
	call csOutputLogTxt(err.number, "明細表示:asEditHTML", CON_DEBUG,"gmf260")

%>
<script language="JavaScript">
<!--
<%
	call csFuncIsCode
%>
function afNumChk()
{
<% 
	For xIdx = 0 to agRecCnt
%>	if (csFuncIsCode(document.frmMeisai.txtJuni<%=xIdx%>,0)==false) {
		return false;
	}
<% 
	Next
%>	
	return true;
}
//指定ページへ
function MovePage(xNum)
{
	if (afNumChk()){
		frmMeisai.hidKensakuHoukou.value=1;
		frmMeisai.hidPhase.value=<% = agintPhase %>;
		frmMeisai.hidRcdNumber.value=<% = agintHyojiKensu%> * (xNum - 2);
		frmMeisai.submit();
	}else{
		frmMeisai.selPage.value=<%=xPage%>;
		return false;
	}
}
//前のデータ
function moveBefore() {
	if (afNumChk()){
		frmMeisai.hidKensakuHoukou.value=2;
		frmMeisai.submit();
	}
}
//次のデータ
function moveAfter() {
	if (afNumChk()){
		frmMeisai.hidKensakuHoukou.value=1;
		frmMeisai.submit();
	}
}
//選択分／未選択
function changeSelect() {
	if (afNumChk()){
		afBtnSet();
	}
}
//全件
function changeAll() {
	if (afNumChk()){
		frmMeisai.hidPhase.value=<%= agintBtnAllFlg %>;
		frmMeisai.hidKensakuHoukou.value=0;
		frmMeisai.hidRcdNumber.value=0;
		frmMeisai.submit();
	}
}
//変更有無設定用
function setChanged() {
	frmMeisai.hidUpFlg.value=1;
	parent.fraKensaku.document.frmKensaku.hidUpFlg.value=1;
}
-->
</script>
<body onload="<% =xstrOnloadAction %>">
	<center>
	<form action="meisai.asp" method="post" name="frmMeisai" target="fraMeisai" onsubmit="return false">
	<!--ボタン・件数部-->
	<table WIDTH="890px" ALIGN="center" BORDER="0" CELLSPACING="0" CELLPADDING="0">
	<tr>
		<td WIDTH="24%" ALIGN="center">
			<input type="button" name="btnSentakuAll" value="全選択" style="width: 75px" onclick="afSetMeisaiCheck(true);">
			<input type="button" name="btnSentakuKaijo" value="全選択解除" style="width: 85px" onclick="afSetMeisaiCheck(false);">		
		</td>
		<td WIDTH="52%" ALIGN="center">
			<table width="100%" BORDER="0" CELLSPACING="0" CELLPADDING="1">
			<tr>
				<td width="20%" align="right">
					<input type="button" value="前のデータ" name="btnBefore"
					 onclick="moveBefore();" style="WIDTH: 75px; visibility:<% =xVisibleBtnPrev %>">
				</td>
				<td width="60%" align="center">
					<table width="100%" BORDER="1" CELLSPACING="0" CELLPADDING="1"
					 BORDERCOLOR="<% = MASTER_TABLE_BORDERCOLOR %>"
					 BORDERCOLORDARK="<% = MASTER_TABLE_BORDERCOLORDARK %>"
					 BORDERCOLORLIGHT="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
					<tr>
						<td ALIGN="center" BGCOLOR="<% = MASTER_TABLE_TITLE %>" nowrap>
							<font color="white">
								件数：<strong><% =agintRcdCnt %></strong>件（
								<select size="1" name="selPage" onchange="MovePage(this.value);" style="WIDTH: 45px">
<%
For xIdx = 1 To xPageMax
	Response.Write vbTab & vbTab & vbTab & vbTab & vbTab & vbTab & vbTab & vbTab & vbTab
	If xIdx = xPage Then
		Response.Write "<option value=" & xIdx & " selected>" & xIdx & "</option>" & vbCRLF
	Else
		Response.Write "<option value=" & xIdx & ">" & xIdx & "</option>" & vbCRLF
	End If
Next
%>								</select>
								 / <% = xPageMax %>ページ）
							</font>
						</td>
					</tr>
					</table>
				</td>
				<td width="20%" align="left">
					<input type="button" value="次のデータ" name="btnAfter"
					 onclick="moveAfter();" style="WIDTH: 75px; visibility:<% =xVisibleBtnNext %>">
				</td>
			</tr>
			</table>
		</td>
		<td WIDTH="24%" ALIGN="left">
			<table CELLSPACING="0" CELLPADDING="1">
			<tr>
				<td>
					<!-- 選択分／未選択 -->
					<input type="button" name="btnSentaku" value="<% =Request("hidBtnMode") %>" style="width: 75px"
					 onclick="changeSelect();">
				</td>
				<td>
					<!-- 全件 -->
					<input type="button" name="btnSentaku" value="全件" style="width: 75px"
					 onclick="changeAll();">
				</td>
				<td>
					<input type="reset" value="入力リセット" name="btnreset" style="width: 75px">
				</td>
			</tr>
			</table>
		</td>
	</tr>
	</table>
	
	<!--見出し・明細部-->
	<table width="920px" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="0" 
	 BORDERCOLOR="<% = MASTER_TABLE_BORDERCOLOR %>"
	 BORDERCOLORDARK="<% = MASTER_TABLE_BORDERCOLORDARK %>"
	 BORDERCOLORLIGHT="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
	<tr HEIGHT="20px" BGCOLOR="<% = MASTER_TABLE_TITLE %>">
		<td WIDTH="14%" ALIGN="center"><font color="white">大分類名</font></td>
		<td WIDTH="12%" ALIGN="center"><font color="white">食材コード</font></td>
		<td WIDTH="28%" ALIGN="center"><font color="white">食材名</font></td>
		<td WIDTH="13%" ALIGN="center"><font color="white">規格</font></td>
		<td WIDTH="4%" ALIGN="center"><font color="white">選択</font></td>
		<td WIDTH="7%" ALIGN="center"><font color="white">優先順位</font></td>
		<td WIDTH="21%" ALIGN="center"><font color="white">仕入先名</font></td>
	</tr>
<%
	'取得レコード分のHTML出力
	For xIdx = 0 To agRecCnt
		xBgColor = MASTER_TABLE_FIELD
		'食材名
		If Left(Trim(agvalTblData(IDX_WORK_ENDDATE,xIdx)),4) = "9999" Then
			xShokuzaiNm = cfSetSpace(agvalTblData(IDX_WORK_SHOKUZAINM,xIdx))
		Else
			xShokuzaiNm = "[終売日：" & Mid(agvalTblData(IDX_WORK_ENDDATE,xIdx),6) & "] " _
						& cfSetSpace(agvalTblData(IDX_WORK_SHOKUZAINM,xIdx))
			'取扱終了日が過ぎている場合は灰色
			If agvalTblData(IDX_WORK_ENDDATE,xIdx) < xstrSystemDate Then
				xBgColor = "DarkGray"
			End If
		End If
		'選択
		xSentakuName = "chkSentaku" & xIdx
		If agvalTblData(IDX_WORK_SENTAKU,xIdx) = "0" Then
			xSentakuChecked = ""
		Else
			xSentakuChecked = " checked"
		End If
		'優先順位
		xYusenName = "txtJuni" & xIdx
		If agvalTblData(IDX_WORK_NEWYUSEN,xIdx) = "9999" Then
			xYusenValue = ""
		Else
			xYusenValue = agvalTblData(IDX_WORK_NEWYUSEN,xIdx)
		End If
%>	<tr HEIGHT="23px" BGCOLOR="<% = xBgColor %>">
		<!--大分類-->
		<td align="left">
			<% = cfSetSpace(agvalTblData(IDX_WORK_DBUNRUINM,xIdx)) %>
			<INPUT type="hidden" name="hidDaibunruiCd<%=xIdx%>" value="<% = agvalTblData(IDX_WORK_DBUNRUICD,xIdx) %>">
		</td>
		<!--食材CD-->
		<td align="right">
			<% = agvalTblData(IDX_WORK_SHOKUZAICD,xIdx) %>
			<INPUT type="hidden" name="hidShokuzaiCd<%=xIdx%>" value="<% = agvalTblData(IDX_WORK_SHOKUZAICD,xIdx) %>">
		</td>
		<!--食材名-->
		<td align="left">
			<% = xShokuzaiNm %>
		</td>
		<!--規格-->
		<td align="left">
			<% = cfSetSpace(agvalTblData(IDX_WORK_KIKAKU,xIdx)) %>
		</td>
		<!--選択-->
		<td align="center">
			<INPUT type="checkbox" name="<% =xSentakuName %>" id="chkSentaku" value="1" onclick="setChanged();"<% =xSentakuChecked %>>

		</td>
		<!--優先順位-->
		<td align="center">
			<INPUT type="text" name="<% =xYusenName %>" value="<% =xYusenValue %>" maxlength="4"
			 style="WIDTH:60px;text-align:right" onchange="setChanged();">
		</td>
		<!--仕入先名-->
		<td align="left">
			<% = cfSetSpace(agvalTblData(IDX_WORK_SHIIRENM,xIdx)) %>
		</td>
	</tr>
<%
	Next
%>
	</table>
	
	<INPUT type="hidden" name="hidKigyoCd" value=<% = aglngKigyoCd %>>				<!--企業CD-->
	<INPUT type="hidden" name="hidUserId"  value=<% = agstrUserId %>>				<!--ﾕｰｻﾞｰID-->
	
	<INPUT type="hidden" name="selKensu"	 value=<% = agintHyojiKensu %>>			<!--表示件数-->
	<INPUT type="hidden" name="selTenpoCd" value=<% = aglngTenpoCd %>>				<!--店舗CD-->
	<INPUT type="hidden" name="selGyotaiCd" value=<% = aglngTenpoCd %>>				<!--業態CD-->
	<INPUT type="hidden" name="selHacchu"	 value=<% = agintHacchu %>>				<!--発注分類CD-->
	<INPUT type="hidden" name="selDaibunrui" value=<% = agintDaibunrui %>>			<!--大分類CD-->
	<INPUT type="hidden" name="selShiire"	 value=<% = agintShiiresaki %>>			<!--仕入先CD-->
	
	<INPUT type="hidden" name="hidPhase" value=<%= agintPhase %>>					<!--ﾌｪｲｽﾞ-->
	<INPUT type="hidden" name="hidKensakuHoukou">									<!--検索方向-->
	<INPUT type="hidden" name="hidRcdNumber" value=<%= agintRcdNum %>>				<!--開始ﾚｺｰﾄﾞ位置-->
	<INPUT type="hidden" name="hidUpFlg"	 value=0>								<!--更新ﾌﾗｸﾞ-->
	<INPUT type="hidden" name="hidMeisaiCnt" value=<%= agRecCnt %>>					<!--明細件数-->
	<INPUT type="hidden" name="hidBtnMode"	 value=<%= Request("hidBtnMode")%>>		<!--ﾎﾞﾀﾝﾓｰﾄﾞ-->
	
	<INPUT type="hidden" name="hidSessionID" value=<%= agstrSessionID %>>			<!--ｾｯｼｮﾝID-->
	<INPUT type="hidden" name="hidSysDate"	 value="<%= agstrSysDate %>">			<!--作成日付-->
	<INPUT type="hidden" name="hidTenpoKbn"	 value="<%= agintTenpoKbn %>">			<!--店舗区分-->
	<INPUT type="hidden" name="hidBtnAllFlg" value="<%= agintBtnAllFlg %>">			<!--全件ボタン-->
	
	<INPUT type="hidden" name="hidKidou" value="<%=agintKidou%>">					<!--起動元判断フラグ-->
	<INPUT type="hidden" name="rdoJyoken" value="<%=agintJyouken%>">				<!--検索条件-->
	<INPUT type="hidden" name="selKigyoList" value="<%=aglngKigyoCd%>">				<!--検索条件-->
	
	</form>
	</center>
</body>
</html>
<%
end sub


Function afCreateWkData()
'************************************************************************
'*  関数名      : Function afCreateWkData()
'*  版数        : 001
'*  機能概要    : マスタよりデータ取得
'*  引数        : 無し
'*  戻り値      : True:成功、False:失敗
'*  備考        :
'*  更新履歴    : 2000/12/01 Ver 001 版数を001とする  by 大谷
'*          	: Rev 12.7.24 店舗の更新制御（削除のみ許可）をできる機能追加対応  by tamura
'*          	: Rev 13.5.07 未承認食材のオーダーブック登録対応(仕入先起動時)  by sato
'*							  オーダーブック自動生成対応 by sato
'************************************************************************
Dim xSql
Dim xTable
Dim xView
Dim xField
Dim xCnt
'Dim xWhereFlg
'Dim apobjCommand		'ｺﾏﾝﾄﾞ


'ｴﾗｰ時も次のｽﾃｯﾌﾟへ進む
On Error Resume Next


	'ﾃﾞﾊﾞｯｸﾞ
	call csOutputLogTxt(err.number, "WK作成:afCreateWkData", CON_DEBUG,"gmf260")
	
	afCreateWkData=false

	if cint(agintJyouken)=1 then
		xTable="M_業態ｵｰﾀﾞﾌﾞｯｸ"
		xField="業態CD"
		xView="VM_企業業態食材"
	else
		xTable="M_ｵｰﾀﾞﾌﾞｯｸ"
		xField="店舗CD"
		xView="VM_企業店舗食材"
	end if
	
	'システム日付・セッションID取得
	agstrSysDate	= cfSetDatetime()	

	objConn.Begintrans

	xSql = "INSERT INTO WM_ｵｰﾀﾞﾌﾞｯｸ (" 
	xSql = xSql & " SESSIONID"
	xSql = xSql & ",作成日時"
	xSql = xSql & ",企業CD"
	xSql = xSql & ",店舗CD"
	xSql = xSql & ",発注分類CD"
	xSql = xSql & ",食材CD"
	xSql = xSql & ",食材名称"
	xSql = xSql & ",優先順位"
	xSql = xSql & ",新優先順位"
	xSql = xSql & ",大分類CD"
	xSql = xSql & ",大分類名称"
	xSql = xSql & ",中分類CD"
	xSql = xSql & ",規格"
	xSql = xSql & ",選択"
	xSql = xSql & ",仕入先CD"
	xSql = xSql & ",仕入先名称"
	xSql = xSql & ",配送区分"
	xSql = xSql & ",検索ﾌﾗｸﾞ"
	xSql = xSql & ",取扱開始日"
	xSql = xSql & ",取扱終了日"
	'add 2014/05/09 sato
	xSql = xSql & ",登録日付)"


	'SELECT
	xSql = xSql & " SELECT" 
	xSql = xSql & " '" & agstrSessionID & "'"
	xSql = xSql & ",'" & agstrSysDate & "'"
	xSql = xSql & ",WK_食材情報.企業CD"
	xSql = xSql & ",WK_食材情報." & xField 
	xSql = xSql & "," & agintHacchu
	xSql = xSql & ",WK_食材情報.企業食材CD"
	xSql = xSql & ",WK_食材情報.企業食材名称"
	xSql = xSql & ",WK_ｵｰﾀﾞﾌﾞｯｸ.優先順位"
	xSql = xSql & ",WK_ｵｰﾀﾞﾌﾞｯｸ.優先順位"
	xSql = xSql & ",WK_食材情報.大分類CD" 
	xSql = xSql & ",M_大分類.大分類名称"
	xSql = xSql & ",WK_食材情報.中分類CD" 
	xSql = xSql & ",CASE WHEN 新仕入先開始日>'" & LEFT(agstrSysDate,10) & "' THEN WK_食材情報.規格 ELSE WK_食材情報.新規格 END" 
	xSql = xSql & ",CASE WHEN WK_ｵｰﾀﾞﾌﾞｯｸ.発注分類CD IS NULL THEN 0 ELSE 1 END"
	if agintKidou="1" then
	'仕入先起動
		xSql = xSql & ",CASE WHEN WK_食材情報.新仕入先開始日>'" & LEFT(agstrSysDate,10) & "' THEN WK_食材情報.仕入先CD ELSE WK_食材情報.新仕入先CD END"
		xSql = xSql & ",CASE WHEN 新仕入先開始日>'" & LEFT(agstrSysDate,10) & "' THEN 旧仕入先.仕入先略称 ELSE 新仕入先.仕入先略称 END"
		xSql = xSql & ",0"
	else
		xSql = xSql & ",CASE WHEN WK_食材情報.配送部門CD <> 0 THEN WK_食材情報.配送部門CD"
		xSql = xSql & "      ELSE CASE WHEN WK_食材情報.新仕入先開始日>'" & LEFT(agstrSysDate,10) & "' THEN WK_食材情報.仕入先CD ELSE WK_食材情報.新仕入先CD END END"
		xSql = xSql & ",CASE WHEN WK_食材情報.配送部門CD <> 0 THEN '(配送)' + WK_配送部門.店舗名称"
		xSql = xSql &      " ELSE CASE WHEN 新仕入先開始日>'" & LEFT(agstrSysDate,10) & "' THEN 旧仕入先.仕入先略称 ELSE 新仕入先.仕入先略称 END END"
		xSql = xSql & ",CASE WHEN WK_食材情報.配送部門CD <> 0 THEN 1 ELSE 0 END"
	end if
	select case agintPhase
	case "1"
		xSql = xSql & ",(CASE WHEN WK_ｵｰﾀﾞﾌﾞｯｸ.発注分類CD IS NULL THEN 0 ELSE 1 END)"
	case "4"
		xSql = xSql & ",(CASE WHEN WK_ｵｰﾀﾞﾌﾞｯｸ設定食材.食材CD IS NULL THEN 1 ELSE 0 END)"
	case else
		xSql = xSql & ",1"
	end select
	xSql = xSql & ",CASE WHEN WK_食材情報.新仕入先開始日>'" & LEFT(agstrSysDate,10) & "' THEN WK_食材情報.取扱開始日 ELSE WK_食材情報.新取扱開始日 END"
	xSql = xSql & ",CASE WHEN WK_食材情報.新仕入先開始日>'" & LEFT(agstrSysDate,10) & "' THEN WK_食材情報.取扱終了日 ELSE WK_食材情報.新取扱終了日 END"
	
	'add 2014/05/09 sato
	xSql = xSql & ",WK_ｵｰﾀﾞﾌﾞｯｸ.登録日付 "
	
	'FROM
	xSql = xSql & " FROM (SELECT * FROM " & xView 
	xSql = xSql &       " WHERE 企業CD=" & aglngKigyoCd 
	xSql = xSql &         " AND " & xField & "=" & aglngTenpoCd
	if agintDaibunrui<>"0" then
		xSql = xSql & " AND 大分類CD=" & agintDaibunrui
	end if
	if left(agstrTaisyoDate,1)<>"0" then
		xSql = xSql & " AND 更新日付 >='" & agstrTaisyoDate & "'"
	end if
	if agintShokuzaiCD_F<>"" then
		xSql = xSql & " AND	企業食材CD >='" & agintShokuzaiCD_F & "'"
	end if
	if agintShokuzaiCD_T<>"" then
		xSql = xSql & " AND 企業食材CD <='" & agintShokuzaiCD_T & "'"
	end if
	if agintShokuzaiNM<>"" then
		xSql = xSql & " AND 企業食材名称 Like '%" & agintShokuzaiNM & "%'"
	end if
	
'---- add-sta (Rev 9.11.20) by y.ikematsu ----
	'半製品は一覧に表示しない
	xSql = xSql & " AND 半製品区分 <> 1 "
'---- add-end (Rev 9.11.20) by y.ikematsu ----	
	
	select case agintDispExpire
	case "0"
		xSql = xSql & " AND (CASE WHEN 新仕入先開始日>'" & LEFT(agstrSysDate,10) & "' THEN 取扱終了日 ELSE 新取扱終了日 END)>='" & LEFT(agstrSysDate,10) & "'"
	case "2"
		xSql = xSql & " AND (CASE WHEN 新仕入先開始日>'" & LEFT(agstrSysDate,10) & "' THEN 取扱終了日 ELSE 新取扱終了日 END)<'" & LEFT(agstrSysDate,10) & "'"
	case else
	end select
	if agintShiiresaki<>"0" then
		if agintHaisoKbn="1" Then
			xSql = xSql & " AND 配送部門CD=" & agintShiiresaki
		else
			xSql = xSql & " AND (CASE WHEN 新仕入先開始日>'" & LEFT(agstrSysDate,10) & "' THEN 仕入先CD ELSE 新仕入先CD END)=" & agintShiiresaki
		end if
	end if
	xSql = xSql & ") WK_食材情報"
	'JOIN
	xSql = xSql & " LEFT JOIN (SELECT * FROM " & xTable
	xSql = xSql &            " WHERE 企業CD=" & aglngKigyoCd 
	xSql = xSql &              " AND " & xField & "=" & aglngTenpoCd
	xSql = xSql &              " AND 発注分類CD =" & agintHacchu & ") WK_ｵｰﾀﾞﾌﾞｯｸ"
	xSql = xSql &  " ON WK_食材情報.企業CD = WK_ｵｰﾀﾞﾌﾞｯｸ.企業CD"
	xSql = xSql & " AND WK_食材情報." & xField & " = WK_ｵｰﾀﾞﾌﾞｯｸ." & xField 
	xSql = xSql & " AND WK_食材情報.企業食材CD = WK_ｵｰﾀﾞﾌﾞｯｸ.食材CD" 
	'JOIN
	xSql = xSql & " LEFT JOIN (SELECT 食材CD,企業CD," & xField & "  FROM " & xTable & " GROUP BY 食材CD,企業CD," & xField & ") AS WK_ｵｰﾀﾞﾌﾞｯｸ設定食材"
	xSql = xSql &  " ON WK_食材情報.企業CD = WK_ｵｰﾀﾞﾌﾞｯｸ設定食材.企業CD"
	xSql = xSql & " AND WK_食材情報." & xField & " = WK_ｵｰﾀﾞﾌﾞｯｸ設定食材." & xField 
	xSql = xSql & " AND WK_食材情報.企業食材CD = WK_ｵｰﾀﾞﾌﾞｯｸ設定食材.食材CD" 
	'JOIN
	xSql = xSql & " LEFT JOIN M_大分類"
	xSql = xSql &  " ON WK_食材情報.企業CD = M_大分類.企業CD"
	xSql = xSql & " AND WK_食材情報.大分類CD = M_大分類.大分類CD" 
	if agintKidou="0" then
		'JOIN
		xSql = xSql & " LEFT JOIN M_企業仕入先 旧仕入先"
		xSql = xSql &  " ON WK_食材情報.企業CD = 旧仕入先.企業CD"
		xSql = xSql & " AND WK_食材情報.仕入先CD = 旧仕入先.仕入先CD" 
		'JOIN
		xSql = xSql & " LEFT JOIN M_企業仕入先 新仕入先"
		xSql = xSql &  " ON WK_食材情報.企業CD = 新仕入先.企業CD"
		xSql = xSql & " AND WK_食材情報.新仕入先CD = 新仕入先.仕入先CD"
		'JOIN
		xSql = xSql & " LEFT JOIN M_店舗 WK_配送部門"
		xSql = xSql &  " ON WK_食材情報.企業CD = WK_配送部門.企業CD"
		xSql = xSql & " AND WK_食材情報.配送部門CD = WK_配送部門.店舗CD" 
	else
		'JOIN
		xSql = xSql & " LEFT JOIN M_仕入先 旧仕入先"
		xSql = xSql &   " ON WK_食材情報.仕入先CD = 旧仕入先.仕入先CD" 
		'JOIN
		xSql = xSql & " LEFT JOIN M_仕入先 新仕入先"
		xSql = xSql &   " ON WK_食材情報.新仕入先CD = 新仕入先.仕入先CD"
	end if
	if agintHattyubunruiDelTenpoFlg = 1 then
	'発注分類店舗削除対象は、指定された発注分類の食材のみ表示
		xSql = xSql & " where WK_ｵｰﾀﾞﾌﾞｯｸ.食材CD Is Not Null "
	end if
	
	
	'2014/05/09 add sato
	'企業未承認食材を含む場合のみUNION
	if (agintShoninFlg = 1) then								
	

		'SELECT
		xSql = xSql & " UNION " 
		xSql = xSql & " SELECT" 
		xSql = xSql & " '" & agstrSessionID & "'"
		xSql = xSql & ",'" & agstrSysDate & "'"
		xSql = xSql & ",WK_食材情報.企業CD"
		xSql = xSql & "," & aglngTenpoCd
		xSql = xSql & "," & agintHacchu
		xSql = xSql & ",WK_食材情報.企業食材CD"
		xSql = xSql & ",WK_食材情報.企業食材名称"
		xSql = xSql & ",WK_ｵｰﾀﾞﾌﾞｯｸ.優先順位"
		xSql = xSql & ",WK_ｵｰﾀﾞﾌﾞｯｸ.優先順位"
		xSql = xSql & ",WK_食材情報.大分類CD" 
		xSql = xSql & ",M_大分類.大分類名称"
		xSql = xSql & ",WK_食材情報.中分類CD" 
		xSql = xSql & ",WK_食材情報.規格" 
		xSql = xSql & ",CASE WHEN WK_ｵｰﾀﾞﾌﾞｯｸ.発注分類CD IS NULL THEN 0 ELSE 1 END"
		xSql = xSql & ",WK_食材情報.業者CD" 
		xSql = xSql & ",M_仕入先.仕入先略称"
		xSql = xSql & ",0"
		
		select case agintPhase
		case "1"
			xSql = xSql & ",(CASE WHEN WK_ｵｰﾀﾞﾌﾞｯｸ.発注分類CD IS NULL THEN 0 ELSE 1 END)"
		case "4"
			xSql = xSql & ",(CASE WHEN WK_ｵｰﾀﾞﾌﾞｯｸ設定食材.食材CD IS NULL THEN 1 ELSE 0 END)"
		case else
			xSql = xSql & ",1"
		end select
		
		xSql = xSql & ",WK_食材情報.取扱開始日" 
		xSql = xSql & ",WK_食材情報.取扱終了日" 
		xSql = xSql & ",WK_ｵｰﾀﾞﾌﾞｯｸ.登録日付 "

		xSql = xSql & " FROM ( "
		xSql = xSql & "		SELECT "
		xSql = xSql & "			企業CD,"
		xSql = xSql & "			企業食材CD,"
		xSql = xSql & "			企業食材名称,"
		xSql = xSql & "			大分類CD,"
		xSql = xSql & "			中分類CD,"
		xSql = xSql & "			規格,"
		xSql = xSql & "			業者CD,"
		xSql = xSql & "			MIN(取扱開始日) 取扱開始日,"
		xSql = xSql & "			MAX(取扱終了日) 取扱終了日,"
		xSql = xSql & "			MAX(更新日付) 最終更新日 "
		xSql = xSql & "		FROM ( "

		'【登録日付】
		xSql = xSql & afGetGyoshaSubQuery("登録日付")

		'【修正日付】
		xSql = xSql & "	UNION "
		xSql = xSql & afGetGyoshaSubQuery("修正日付")

		'【企業反映日付】
		xSql = xSql & "	UNION "
		xSql = xSql & afGetGyoshaSubQuery("企業反映日付")

		'【新規作成日時】
		xSql = xSql & "	UNION "
		xSql = xSql & afGetGyoshaSubQuery("新規作成日時")
		
		xSql = xSql & "			) M_業者食材 "
		          
		xSql = xSql & "		GROUP BY "
		xSql = xSql & "			M_業者食材.企業CD,"
		xSql = xSql & "			企業食材CD,"
		xSql = xSql & "			企業食材名称,"
		xSql = xSql & "			大分類CD,"
		xSql = xSql & "			中分類CD,"
		xSql = xSql & "			規格,"
		xSql = xSql & "			業者CD "

		xSql = xSql & ") WK_食材情報"
				
		
		'JOIN
		xSql = xSql & " LEFT JOIN (SELECT * FROM " & xTable
		xSql = xSql &            " WHERE 企業CD=" & aglngKigyoCd 
		xSql = xSql &              " AND " & xField & "=" & aglngTenpoCd
		xSql = xSql &              " AND 発注分類CD =" & agintHacchu & ") WK_ｵｰﾀﾞﾌﾞｯｸ"
		xSql = xSql &  " ON WK_食材情報.企業CD = WK_ｵｰﾀﾞﾌﾞｯｸ.企業CD"
		xSql = xSql & " AND WK_食材情報.企業食材CD = WK_ｵｰﾀﾞﾌﾞｯｸ.食材CD" 
		
		'JOIN
		xSql = xSql & " LEFT JOIN (SELECT 食材CD,企業CD," & xField & "  FROM " & xTable & " GROUP BY 食材CD,企業CD," & xField & ") AS WK_ｵｰﾀﾞﾌﾞｯｸ設定食材"
		xSql = xSql &  " ON WK_食材情報.企業CD = WK_ｵｰﾀﾞﾌﾞｯｸ設定食材.企業CD"
		xSql = xSql & " AND WK_食材情報.企業食材CD = WK_ｵｰﾀﾞﾌﾞｯｸ設定食材.食材CD" 
		
		'JOIN
		xSql = xSql & " LEFT JOIN M_大分類"
		xSql = xSql &  " ON WK_食材情報.企業CD = M_大分類.企業CD"
		xSql = xSql & " AND WK_食材情報.大分類CD = M_大分類.大分類CD" 

		'JOIN
		xSql = xSql & " LEFT JOIN M_仕入先 "
		xSql = xSql &   " ON WK_食材情報.業者CD = M_仕入先.仕入先CD" 
		
		xSql = xSql & " WHERE NOT EXISTS ( "
		
		'FROM
		xSql = xSql & "		SELECT * FROM " & xView & " VM "
		xSql = xSql &       " WHERE 企業CD=" & aglngKigyoCd 
		xSql = xSql &         " AND " & xField & "=" & aglngTenpoCd
		if agintDaibunrui<>"0" then
			xSql = xSql & " AND 大分類CD=" & agintDaibunrui
		end if
		if left(agstrTaisyoDate,1)<>"0" then
			xSql = xSql & " AND 更新日付 >='" & agstrTaisyoDate & "'"
		end if
		if agintShokuzaiCD_F<>"" then
			xSql = xSql & " AND	企業食材CD >='" & agintShokuzaiCD_F & "'"
		end if
		if agintShokuzaiCD_T<>"" then
			xSql = xSql & " AND 企業食材CD <='" & agintShokuzaiCD_T & "'"
		end if
		if agintShokuzaiNM<>"" then
			xSql = xSql & " AND 企業食材名称 Like '%" & agintShokuzaiNM & "%'"
		end if
	
		xSql = xSql & " AND 半製品区分 <> 1 "
	
		select case agintDispExpire
		case "0"
			xSql = xSql & " AND (CASE WHEN 新仕入先開始日>'" & LEFT(agstrSysDate,10) & "' THEN 取扱終了日 ELSE 新取扱終了日 END)>='" & LEFT(agstrSysDate,10) & "'"
		case "2"
			xSql = xSql & " AND (CASE WHEN 新仕入先開始日>'" & LEFT(agstrSysDate,10) & "' THEN 取扱終了日 ELSE 新取扱終了日 END)<'" & LEFT(agstrSysDate,10) & "'"
		case else
		end select
		
		if agintShiiresaki<>"0" then
			if agintHaisoKbn="1" Then
				xSql = xSql & " AND 配送部門CD=" & agintShiiresaki
			else
				xSql = xSql & " AND (CASE WHEN 新仕入先開始日>'" & LEFT(agstrSysDate,10) & "' THEN 仕入先CD ELSE 新仕入先CD END)=" & agintShiiresaki
			end if
		end if

		xSql = xSql & "	AND VM.企業CD = WK_食材情報.企業CD "
		xSql = xSql & "	AND VM.企業食材CD = WK_食材情報.企業食材CD "
 		xSql = xSql & "	) "
		
		if left(agstrTaisyoDate,1)<>"0" then
			xSql = xSql & " AND 最終更新日 >='" & agstrTaisyoDate & "'"
		end if
		
		select case agintDispExpire
		case "0" '0:取扱中のみ表示
			xSql = xSql & " AND 取扱終了日 >='" & LEFT(agstrSysDate,10) & "'"
		case "2" '2:終了分のみ表示
			xSql = xSql & " AND 取扱終了日 <'" & LEFT(agstrSysDate,10) & "'"
		end select


		if agintHattyubunruiDelTenpoFlg = 1 then
		'発注分類店舗削除対象は、指定された発注分類の食材のみ表示
			xSql = xSql & " AND WK_ｵｰﾀﾞﾌﾞｯｸ.食材CD Is Not Null "
		end if
	
	end if

	xCnt=0
	objconn.execute xSql,xCnt
	
	if err<>0 then
		objConn.RollbackTrans
		call csOutputLogTxt(err.number, "afCreateWkData:" & err.Description, "Error","gmf260")
		call asMsgHTML("データ取得に失敗しました","")
		exit function
	end if

	objConn.CommitTrans	
	
	if xCnt=0 then
		call asMsgHTML("検索データはありませんでした","")
		exit function
	end if
	
'	if agintJyouken = 0 then
'		if agintHacchu = "" then
'			call asMsgHTML("発注分類マスタのデータが登録されていません。","検索をやり直してください。")
'			exit function
'		end if
'		if agintShiiresaki = "" then
'			call asMsgHTML("店舗仕入先マスタのデータが登録されていません。","検索をやり直してください。")
'			exit function		 
'		end if
'	else
'		if agintHacchu = "" then
'			call asMsgHTML("業態発注分類マスタのデータが登録されていません。","検索をやり直してください。")
'			exit function
'		end if
'		if agintShiiresaki = "" then
'			call asMsgHTML("企業仕入先マスタのデータが登録されていません。","検索をやり直してください。")
'			exit function		 
'		end if
'	end if
	
	'DB接続
'	call cfConnectDatabase

	'ｵﾌﾞｼﾞｪｸﾄ生成
'	Set apobjCommand = Server.CreateObject ("ADODB.Command")
	
	'業態ｵｰﾀﾞｰﾌﾞｯｸ更新処理
'	With apobjCommand
		'ｺﾈｸﾄ
'		Set .ActiveConnection = objConn
		'TimeOut時間の設定
'		.CommandTimeout = SQL_TIMEOUT
		'ｺﾏﾝﾄﾞﾀｲﾌﾟをｽﾄｱﾄﾞに設定
'		.CommandType = 4
		'ｽﾄｱﾄﾞ名設定	
'		.CommandText = "PM_ｵｰﾀﾞﾌﾞｯｸWK取得"
		'ﾊﾟﾗﾒｰﾀ設定
'		.Parameters.Append .CreateParameter("Return_Value",3,4)						'結果戻り値
'		.Parameters.Append .CreateParameter("KigyouCd",3,1,,aglngKigyoCd)			'企業CD
'		.Parameters.Append .CreateParameter("TenpoCd",3,1,,aglngTenpoCd)			'店舗CD
'		.Parameters.Append .CreateParameter("HacchuCd",3,1,,agintHacchu)			'発注分類
'		.Parameters.Append .CreateParameter("DaibunruiCd",3,1,,agintDaibunrui)		'大分類CD
'		.Parameters.Append .CreateParameter("ShiiresakiCd",3,1,,agintShiiresaki)	'仕入先CD
'		.Parameters.Append .CreateParameter("PhaseCd",3,1,,agintPhase)				'ﾌｪｲｽﾞ
'		.Parameters.Append .CreateParameter("SessionID",200,1,20,agstrSessionID)	'ｾｯｼｮﾝID
'		.Parameters.Append .CreateParameter("SysDate",200,1,19,agstrSysDate)		'作成日時
'		.Parameters.Append .CreateParameter("Jyouken",3,1,,agintJyouken)			'検索条件 2001/11/19 miyagi
'		.Parameters.Append .CreateParameter("DispExpire",3,1,,agintDispExpire)		'終了分表示フラグ
'		.Parameters.Append .CreateParameter("TaisyoDate",200,1,19,agstrTaisyoDate)	'検索日時
'		.Parameters.Append .CreateParameter("Kidou",3,1,,agintKidou)				'起動元フラグ
	
'		.Parameters.Append .CreateParameter("ShokCD_F",200,1,13,agintShokuzaiCD_F)	'食材CD：開始 → 追加
'		.Parameters.Append .CreateParameter("ShokCD_T",200,1,13,agintShokuzaiCD_T)	'食材CD：終了 → 追加
'		.Parameters.Append .CreateParameter("ShokNM",200,1,52,agintShokuzaiNM)		'食材名 → 追加
'		.Parameters.Append .CreateParameter("Haiso",3,1,,agintHaisoKbn)				'配送区分 → 追加

'		Err.number = 0
		
		'実行
'		.Execute
'		If Err.number <> 0 Then
'			objConn.RollbackTrans
'			call csOutputLogTxt(err.number, err.Description, "Error","gmf260")
'			call asMsgHTML("データ取得に失敗しました","")
'			exit function
'		End If
		
		'戻り値により画面表示
'		select case apobjCommand.Parameters("Return_Value").Value
'		case 100
		'発注分類マスタにデータナシ
'			objConn.RollbackTrans
'			call asMsgHTML("発注分類マスタのデータが存在しません。","検索をやり直してください。")
'			exit function
'		
'		case 110
			'業態発注分類マスタにデータナシ
'			objConn.RollbackTrans
'			call asMsgHTML("業態発注分類マスタのデータが存在しません。","検索をやり直してください。")
'			exit function
			
'		case 200
		'大分類マスタにデータナシ
'			objConn.RollbackTrans
'			call asMsgHTML("大分類マスタのデータが存在しません。","検索をやり直してください。")
'			exit function
		
'		case 300
		'仕入先マスタにデータナシ
'			objConn.RollbackTrans
'			call asMsgHTML("店舗仕入先マスタにデータが存在しません。","検索をやり直してください。")
'			exit function
'		case 99
		'仕入先マスタにデータナシ
'			objConn.RollbackTrans
'			call asMsgHTML("検索データはありませんでした","")
'			exit function
'		case 0
'			objConn.CommitTrans	
'		case else
		'失敗
'			objConn.RollbackTrans
'			call csOutputLogTxt(apobjCommand.Parameters("Return_Value").Value, err.Description, "Error","gmf260")
'			call asMsgHTML("WKテーブルの作成に失敗しました。","" & apobjCommand.Parameters("Return_Value").Value & "")
'			exit function		
'		end select
		
'	End With


	'ｵﾌﾞｼﾞｪｸﾄ解放
'	Set apobjCommand = Nothing

	afCreateWkData=true
	
End Function

Function afGetGyoshaSubQuery(pDateNm)
'************************************************************************
'*  関数名      : Sub afGetGyoshaSubQuery()
'*  版数        : 001
'*  機能概要    : 業者食材取得用のサブクエリーSQLを作成
'*  引数        : pDateNm
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴    : 2000/12/01 Ver 001 版数を001とする  by 佐藤
'************************************************************************
Dim xSql

		xSql = xSql & "			SELECT "
		xSql = xSql & "				M_業者.企業CD,"
		xSql = xSql & "				M_業者.企業食材CD,"
		xSql = xSql & "				M_業者.企業食材名称,"
		xSql = xSql & "				M_業者.大分類CD,"
		xSql = xSql & "				M_業者.中分類CD,"
		xSql = xSql & "				M_業者.規格,"
		xSql = xSql & "				M_業者.業者CD,"
		xSql = xSql & "				M_業者.取扱開始日,"
		
		'店舗が業態かで異なる
		if cint(agintJyouken)=1 then
		'業態
			xSql = xSql & "				M_業者.取扱終了日,"
		else
		'店舗
			xSql = xSql & "				CASE WHEN M_業者.取扱終了日 > M_店舗仕入.取引終了日 THEN M_店舗仕入.取引終了日 ELSE M_業者.取扱終了日 END 取扱終了日,"
		end if		
		
		xSql = xSql & "				M_業者." & pDateNm & " as 更新日付 "
		xSql = xSql & "			FROM "
		xSql = xSql & "				M_業者企業食材 M_業者"
		
		'店舗選択時のみ
		if cint(agintJyouken)=0 then
			xSql = xSql & "			LEFT JOIN M_店舗仕入先選択 M_店舗仕入"
			xSql = xSql & "			ON  M_業者.企業CD = M_店舗仕入.企業CD"
			xSql = xSql & "			AND M_業者.業者CD = M_店舗仕入.仕入先CD"
			xSql = xSql & "			AND M_店舗仕入.店舗CD = " & aglngTenpoCd
		end if
		
		xSql = xSql & "			WHERE"
		xSql = xSql & "				M_業者.企業CD = " & aglngKigyoCd 
		xSql = xSql & "				AND M_業者.業者CD = " & agintShiiresaki
		xSql = xSql & "				AND M_業者.企業食材CD <> '' "
		if agintDaibunrui<>"0" then
			xSql = xSql & "			AND 大分類CD=" & agintDaibunrui
		end if		
		if agintShokuzaiCD_F<>"" then
			xSql = xSql & " AND	企業食材CD >='" & agintShokuzaiCD_F & "'"
		end if
		
		if agintShokuzaiCD_T<>"" then
			xSql = xSql & " AND 企業食材CD <='" & agintShokuzaiCD_T & "'"
		end if
		
		if agintShokuzaiNM<>"" then
			xSql = xSql & " AND 企業食材名称 Like '%" & agintShokuzaiNM & "%'"
		end if

		afGetGyoshaSubQuery = xSql

End Function


Sub afGetData()
'************************************************************************
'*  関数名      : Sub afGetData()
'*  版数        : 001
'*  機能概要    : 企業食材マスタよりデータ取得
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴    : 2000/12/01 Ver 001 版数を001とする  by 大谷
'************************************************************************


	'検索開始レコード位置設定 
	agintRcdCnt = 0
	
	select case agintPhase
	'選択のみ表示
	case "1"
		agstrSQL = "SELECT SESSIONID,作成日時,企業CD,店舗CD,発注分類CD,食材CD,食材名称" 
		agstrSQL = agstrSQL & ",優先順位,新優先順位,大分類CD,大分類名称,規格,選択,仕入先CD,仕入先名称"
		agstrSQL = agstrSQL & ",取扱開始日,取扱終了日"		'追加
		agstrSQL = agstrSQL & " "
		agstrSQL = agstrSQL & "FROM WM_ｵｰﾀﾞﾌﾞｯｸ WITH (NOLOCK)"
		agstrSQL = agstrSQL & " " 
		agstrSQL = agstrSQL & "WHERE SESSIONID ='" & agstrSessionID & "'"
		agstrSQL = agstrSQL & " AND 作成日時 = '" & agstrSysDate & "'"
		agstrSQL = agstrSQL & " AND 企業CD = " & aglngKigyoCd 
		agstrSQL = agstrSQL & " AND 店舗CD = " & aglngTenpoCd 
		agstrSQL = agstrSQL & " AND 発注分類CD = " & agintHacchu 
		agstrSQL = agstrSQL & " AND 検索ﾌﾗｸﾞ = 1"
		agstrSQL = agstrSQL & " ORDER BY 優先順位,大分類CD,中分類CD,食材CD"
	case "2"
	'選択分
		agstrSQL = "SELECT SESSIONID,作成日時,企業CD,店舗CD,発注分類CD,食材CD,食材名称" 
		agstrSQL = agstrSQL & ",優先順位,新優先順位,大分類CD,大分類名称,規格,選択,仕入先CD,仕入先名称"
		agstrSQL = agstrSQL & ",取扱開始日,取扱終了日"		'追加
		agstrSQL = agstrSQL & " "
		agstrSQL = agstrSQL & "FROM WM_ｵｰﾀﾞﾌﾞｯｸ WITH (NOLOCK)"
		agstrSQL = agstrSQL & " " 
		agstrSQL = agstrSQL & "WHERE SESSIONID ='" & agstrSessionID & "'"
		agstrSQL = agstrSQL & " AND 作成日時 = '" & agstrSysDate & "'"
		agstrSQL = agstrSQL & " AND 企業CD = " & aglngKigyoCd 
		agstrSQL = agstrSQL & " AND 店舗CD = " & aglngTenpoCd 
		agstrSQL = agstrSQL & " AND 発注分類CD = " & agintHacchu 
		agstrSQL = agstrSQL & " AND 選択 = 1"
		agstrSQL = agstrSQL & " ORDER BY 新優先順位,大分類CD,中分類CD,食材CD"
	case "4"
	'未選択のみ表示・未選択
		agstrSQL = "SELECT SESSIONID,作成日時,企業CD,店舗CD,発注分類CD,食材CD,食材名称" 
		agstrSQL = agstrSQL & ",優先順位,新優先順位,大分類CD,大分類名称,規格,選択,仕入先CD,仕入先名称"
		agstrSQL = agstrSQL & ",取扱開始日,取扱終了日"		'追加
		agstrSQL = agstrSQL & " "
		agstrSQL = agstrSQL & "FROM WM_ｵｰﾀﾞﾌﾞｯｸ WITH (NOLOCK)"
		agstrSQL = agstrSQL & " " 
		agstrSQL = agstrSQL & "WHERE SESSIONID ='" & agstrSessionID & "'"
		agstrSQL = agstrSQL & " AND 作成日時 = '" & agstrSysDate & "'"
		agstrSQL = agstrSQL & " AND 企業CD = " & aglngKigyoCd 
		agstrSQL = agstrSQL & " AND 店舗CD = " & aglngTenpoCd 
		agstrSQL = agstrSQL & " AND 発注分類CD = " & agintHacchu 
		agstrSQL = agstrSQL & " AND 検索ﾌﾗｸﾞ = 1"
		agstrSQL = agstrSQL & " ORDER BY 大分類CD,中分類CD,食材CD"
	case "5"
	'未選択のみ表示・未選択
		agstrSQL = "SELECT SESSIONID,作成日時,企業CD,店舗CD,発注分類CD,食材CD,食材名称" 
		agstrSQL = agstrSQL & ",優先順位,新優先順位,大分類CD,大分類名称,規格,選択,仕入先CD,仕入先名称"
		agstrSQL = agstrSQL & ",取扱開始日,取扱終了日"		'追加
		agstrSQL = agstrSQL & " "
		agstrSQL = agstrSQL & "FROM WM_ｵｰﾀﾞﾌﾞｯｸ WITH (NOLOCK)"
		agstrSQL = agstrSQL & " " 
		agstrSQL = agstrSQL & "WHERE SESSIONID ='" & agstrSessionID & "'" 
		agstrSQL = agstrSQL & " AND 作成日時 = '" & agstrSysDate & "'" 
		agstrSQL = agstrSQL & " AND 企業CD = " & aglngKigyoCd 
		agstrSQL = agstrSQL & " AND 店舗CD = " & aglngTenpoCd 
		agstrSQL = agstrSQL & " AND 発注分類CD = " & agintHacchu 
		agstrSQL = agstrSQL & " AND 選択 = 0" 
		agstrSQL = agstrSQL & " ORDER BY 大分類CD,中分類CD,食材CD"
	case else
	'検索・全件
		agstrSQL = "SELECT SESSIONID,作成日時,企業CD,店舗CD,発注分類CD,食材CD,食材名称" 
		agstrSQL = agstrSQL & ",優先順位,新優先順位,大分類CD,大分類名称,規格,選択,仕入先CD,仕入先名称"
		agstrSQL = agstrSQL & ",取扱開始日,取扱終了日"		'追加
		agstrSQL = agstrSQL & " "
		agstrSQL = agstrSQL & "FROM WM_ｵｰﾀﾞﾌﾞｯｸ WITH (NOLOCK)"
		agstrSQL = agstrSQL & " " 
		agstrSQL = agstrSQL & "WHERE SESSIONID ='" & agstrSessionID & "'" 
		agstrSQL = agstrSQL & " AND 作成日時 = '" & agstrSysDate & "'" 
		agstrSQL = agstrSQL & " AND 企業CD = " & aglngKigyoCd 
		agstrSQL = agstrSQL & " AND 店舗CD = " & aglngTenpoCd 
		agstrSQL = agstrSQL & " AND 発注分類CD = " & agintHacchu 
		agstrSQL = agstrSQL & " AND 検索ﾌﾗｸﾞ = 1" 
		agstrSQL = agstrSQL & " ORDER BY 大分類CD,中分類CD,食材CD"
	end select
	

	'Response.Write "<!--" & agstrSQL & "-->" & vbCRLF
	'検索データの取得
	'cfMkSearchTbl(SQL文、検索方向、表示件数、検索開始レコード位置、検索結果レコード数、結果格納配列、データベース接続解除）
	agintResultFlg = cfMkSearchTbl(agstrSQL,agintKensakuHoko,agintHyojiKensu,agintRcdNum,agintRcdCnt,agvalTblData,false)
	
	select case agintResultFlg
	'データ無し処理
	case SQL_DATA_NONE
'		call asMsgHTML("検索データはありませんでした","")
		agRecCnt=-1
		call asEditHTML
	
	'他ユーザからのデータ削除時の処理
	case SQL_DATA_DEL
		call asMsgHTML("ユーザによりデータが削除されています。","検索をやり直してください。")

	case SQL_NG
		call csOutputLogTxt(err.number, err.Description, "Error","gmf260")
		call asMsgHTML("データベースエラー(管理者に問い合わせてください)","")
		
	'HTML文作成
	case else
		agRecCnt=ubound(agvalTblData,2)
		call asEditHTML
	end select
	
end sub


Function afWkUpdate()
'************************************************************************
'*  関数名      : Function afWkUpdate()
'*  版数        : 001
'*  機能概要    : ワークテーブルに新優先順位を更新
'*  引数        : 無し
'*  戻り値      : True:成功、False:失敗
'*  備考        :
'*  更新履歴    : 2001/03/15 Ver 001 版数を001とする  by 大谷
'*  更新履歴    : 2006/11/17 Ver 002 ｽﾄｱﾄﾞ廃止(内容も合わせて見直し)  by 山村
'************************************************************************
Dim xSql	
Dim xIdx
Dim xCnt

'Dim apobjCommand		'ｺﾏﾝﾄﾞ
'Dim apintSentaku		'選択区分
'Dim apintJuni			'優先順位
'Dim apintMeisaiCnt		'明細件数


'ｴﾗｰ時も次のｽﾃｯﾌﾟへ進む
On Error Resume Next
	
	afWkUpdate=false
	
	'明細件数セット
	xCnt=cint(Request("hidMeisaiCnt"))
	if xCnt<0 then
		afWkUpdate=true
		exit function
	end if 
	
	objConn.Begintrans
	
	for xIdx=0 to xCnt
		xSql = "UPDATE WM_ｵｰﾀﾞﾌﾞｯｸ SET"
		if Request("txtJuni" & xIdx)="0" or Request("txtJuni" & xIdx)="" then
			xSql = xSql & " 新優先順位=9999" 
		else
			xSql = xSql & " 新優先順位=" & Request("txtJuni" & xIdx)
		end if
		'選択区分
		if (Request("chkSentaku" & xIdx)="") then
			'未選択
			xSql = xSql & ",選択=0"
		else
			'選択
			xSql = xSql & ",選択=1"
		end if
		xSql = xSql & " WHERE SESSIONID = '" & agstrSessionID & "'"
		xSql = xSql &   " AND 作成日時 = '" & agstrSysDate & "'"
		xSql = xSql &   " AND 企業CD = " & aglngKigyoCd
		xSql = xSql &   " AND 店舗CD = " & aglngTenpoCd
		xSql = xSql &   " AND 発注分類CD = " & agintHacchu
		xSql = xSql &   " AND 食材CD = '" & Request("hidShokuzaiCd" & xIdx) & "'"
		
		objconn.execute xSql
		
		if err<>0 then
			objConn.RollbackTrans
			call csOutputLogTxt(err.number, "afWkUpdate:" & err.Description, "Error","gmf260")
			call asMsgHTML("WK更新に失敗しました","")
			exit function
		end if
		
	next	
	
	objConn.CommitTrans
	
	'DB接続
'	call cfConnectDatabase

	'ｵﾌﾞｼﾞｪｸﾄ生成
'	Set apobjCommand = Server.CreateObject ("ADODB.Command")
	
	'明細件数セット
'	apintMeisaiCnt = cint(Request("hidMeisaiCnt"))

'	if apintMeisaiCnt<0 then
'		afWkUpdate=true
'		exit function
'	end if 
	
'	for agintI = 0 to apintMeisaiCnt
		'選択区分
'		if (Request("chkSentaku" & agintI)="") then
'			apintSentaku = 0	'未選択
'		else
'			apintSentaku = 1	'選択
'		end if
		
		'明細データセット（食材CD・選択区分・優先順位）
'		agstrMeisaiData = agstrMeisaiData & right("             " & Request("hidShokuzaiCd" & agintI),13) & apintSentaku & right("0000" & Request("txtJuni" & agintI),4)
	
'	next
	
	'ｵｰﾀﾞｰﾌﾞｯｸ更新処理
'	With apobjCommand
		'ｺﾈｸﾄ
'		Set .ActiveConnection = objConn
		'TimeOut時間の設定
'		.CommandTimeout = SQL_TIMEOUT
		'ｺﾏﾝﾄﾞﾀｲﾌﾟをｽﾄｱﾄﾞに設定
'		.CommandType = 4
		'ｽﾄｱﾄﾞ名設定	
'		.CommandText = "PM_ｵｰﾀﾞﾌﾞｯｸWK更新"
		'ﾊﾟﾗﾒｰﾀ設定
'		.Parameters.Append .CreateParameter("SessionID",200,1,20,agstrSessionID)	'ｾｯｼｮﾝID
'		.Parameters.Append .CreateParameter("SysDate",200,1,19,agstrSysDate)		'作成日時
'		.Parameters.Append .CreateParameter("KigyouCd",3,1,,aglngKigyoCd)			'企業CD
'		.Parameters.Append .CreateParameter("TenpoCd",3,1,,aglngTenpoCd)			'店舗CD
'		.Parameters.Append .CreateParameter("HacchuCd",3,1,,agintHacchu)			'発注分類
'		.Parameters.Append .CreateParameter("MeisaiData",200,1,450,agstrMeisaiData)	'明細データ
'		.Parameters.Append .CreateParameter("MeisaiCnt",3,1,,apintMeisaiCnt+1)		'明細カウント
	

'		Err.number = 0
		
		'実行
'		.Execute
'		If Err.number <> 0 Then
'			objConn.RollbackTrans
'			call csOutputLogTxt(err.number, err.Description, "Error","gmf260")
'			call asMsgHTML("データ更新に失敗しました","")
'			exit function
'		End If
		
'	End With

	'ｵﾌﾞｼﾞｪｸﾄ解放
'	Set apobjCommand = Nothing

	afWkUpdate=true
	
End Function


Function afUpdate()
'************************************************************************
'*  関数名      : Function afUpdate()
'*  版数        : 001
'*  機能概要    : 更新処理
'*  引数        : 無し
'*  戻り値      : True:成功、False:失敗
'*  備考        :
'*  更新履歴    : 2000/12/01 Ver 001 版数を001とする  by 大谷
'*  更新履歴    : 2006/11/17 Ver 002 ｽﾄｱﾄﾞ廃止(内容も合わせて見直し)  by 山村
'************************************************************************
Dim xSql
Dim xTable
Dim xField
'Dim apobjCommand		'ｺﾏﾝﾄﾞ

'ｴﾗｰ時も次のｽﾃｯﾌﾟへ進む
On Error Resume Next
	
	afUpdate=false

	if cint(agintJyouken)=1 then
		xTable="M_業態ｵｰﾀﾞﾌﾞｯｸ"
		xField="業態CD"
	else
		xTable="M_ｵｰﾀﾞﾌﾞｯｸ"
		xField="店舗CD"
	end if
	
	objconn.BeginTrans
	
	xSql = "DELETE " & xTable
	xSql = xSql & " FROM " & xTable
	xSql = xSql & " INNER JOIN"
	xSql = xSql &         " (SELECT * FROM WM_ｵｰﾀﾞﾌﾞｯｸ"
	xSql = xSql &          " WHERE SESSIONID = '" & agstrSessionID & "'"
	xSql = xSql &            " AND 作成日時 = '" & agstrSysDate & "'"
	xSql = xSql &            " AND 企業CD = " & aglngKigyoCd
	xSql = xSql &            " AND 店舗CD = " & aglngTenpoCd
	xSql = xSql &            " AND 発注分類CD = " & agintHacchu & ") TMP_ｵｰﾀﾞﾌﾞｯｸ"
	xSql = xSql &  " ON " & xTable & ".企業CD=TMP_ｵｰﾀﾞﾌﾞｯｸ.企業CD" 
	xSql = xSql & " AND " & xTable & "." & xField & "=TMP_ｵｰﾀﾞﾌﾞｯｸ.店舗CD"
	xSql = xSql & " AND " & xTable & ".発注分類CD=TMP_ｵｰﾀﾞﾌﾞｯｸ.発注分類CD"
	xSql = xSql & " AND " & xTable & ".食材CD=TMP_ｵｰﾀﾞﾌﾞｯｸ.食材CD"

	objconn.execute xSql
	
	if err<>0 then
		objConn.RollbackTrans
		call csOutputLogTxt(err.number, "afUpdate(DELETE):" & err.Description, "Error","gmf260")
		call asMsgHTML("更新に失敗しました","")
		exit function
	end if

	xSql = "INSERT INTO " & xTable & "(" 
	xSql = xSql & " 企業CD" 
	xSql = xSql & "," & xField 
	xSql = xSql & ",発注分類CD"
	xSql = xSql & ",食材CD" 
	xSql = xSql & ",優先順位" 
	xSql = xSql & ",ﾕｰｻﾞID" 
	xSql = xSql & ",更新日付"
	
	'add 2014/05/09 sato
	xSql = xSql & ",登録日付)"
	
	xSql = xSql & " SELECT" 
	xSql = xSql & " 企業CD"
	xSql = xSql & ",店舗CD"
	xSql = xSql & ",発注分類CD" 
	xSql = xSql & ",食材CD"
	xSql = xSql & ",新優先順位"
	xSql = xSql & ",'" & agstrUserId & "'"
	xSql = xSql & ",'" & cfSetDatetime() & "'"
	
	'add 2014/05/09 sato
	xSql = xSql & ",CASE WHEN 登録日付 IS NULL THEN '" & cfSetDatetime() & "' ELSE 登録日付 END "
	
	xSql = xSql & " FROM WM_ｵｰﾀﾞﾌﾞｯｸ"
	xSql = xSql & " WHERE SESSIONID = '" & agstrSessionID & "'"
	xSql = xSql &   " AND 作成日時 = '" & agstrSysDate & "'"
	xSql = xSql &   " AND 企業CD = " & aglngKigyoCd
	xSql = xSql &   " AND 店舗CD = " & aglngTenpoCd
	xSql = xSql &   " AND 発注分類CD = " & agintHacchu 
	xSql = xSql &   " AND 選択=1"

	objconn.execute xSql
	
	if err<>0 then
		objConn.RollbackTrans
		call csOutputLogTxt(err.number, "afUpdate(INSERT):" & err.Description, "Error","gmf260")
		call asMsgHTML("更新に失敗しました","")
		exit function
	end if
	 
	objConn.CommitTrans
		
	'DB接続
'	call cfConnectDatabase

	'ｵﾌﾞｼﾞｪｸﾄ生成
'	Set apobjCommand = Server.CreateObject ("ADODB.Command")

	
	'業態ｵｰﾀﾞｰﾌﾞｯｸ更新処理
'	With apobjCommand
		'ｺﾈｸﾄ
'		Set .ActiveConnection = objConn
		'TimeOut時間の設定
'		.CommandTimeout = SQL_TIMEOUT
		'ｺﾏﾝﾄﾞﾀｲﾌﾟをｽﾄｱﾄﾞに設定
'		.CommandType = 4
		'ｽﾄｱﾄﾞ名設定	
'		.CommandText = "PM_ｵｰﾀﾞﾌﾞｯｸ更新"
		'ﾊﾟﾗﾒｰﾀ設定

'		.Parameters.Append .CreateParameter("Return_Value",3,4)						'結果戻り値
'		.Parameters.Append .CreateParameter("SessionID",200,1,20,agstrSessionID)	'ｾｯｼｮﾝID
'		.Parameters.Append .CreateParameter("SysDate",200,1,19,agstrSysDate)		'作成日時
'		.Parameters.Append .CreateParameter("KigyouCd",3,1,,aglngKigyoCd)			'企業CD
'		.Parameters.Append .CreateParameter("TenpoCd",3,1,,aglngTenpoCd)			'店舗CD
'		.Parameters.Append .CreateParameter("HacchuCd",3,1,,agintHacchu)			'発注分類
'		.Parameters.Append .CreateParameter("UserID",200,1,8,agstrUserId)			'ﾕｰｻﾞｰID
'		.Parameters.Append .CreateParameter("Jyouken",3,1,,agintJyouken)			'検索条件 2001/11/19 miyagi
'
'		Err.number = 0
		

		'実行
'		.Execute
'		If Err.number <> 0 Then
'			objConn.RollbackTrans
'			call csOutputLogTxt(err.number, err.Description, "Error","gmf260")
'			call asMsgHTML("更新に失敗しました","")
'			exit function
'		End If
		
		'戻り値により画面表示
'		select case apobjCommand.Parameters("Return_Value").Value
'		case 100
'			objConn.RollbackTrans
'			'発注分類マスタにデータナシ
'			call asMsgHTML("発注分類マスタのデータが存在しません。","検索をやり直してください。")
'			exit function
'		case 110
'			objConn.RollbackTrans
'			'業態発注分類マスタにデータナシ
'			call asMsgHTML("業態発注分類マスタのデータが存在しません。","検索をやり直してください。")
'			exit function
'		end select
'		
'	End With


	'ｵﾌﾞｼﾞｪｸﾄ解放
'	Set apobjCommand = Nothing

	afUpdate=true
	
	
end function
%>

<%
Sub asMsgHTML(apstrMsg1,apstrMsg2)
'************************************************************************
'*  関数名      : Sub asMsgHTML()
'*  版数        : 001
'*  機能概要    : メッセージHTML文作成
'*  引数        : apstrMsg1
'*              : apstrMsg2
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴    : 2000/12/01 Ver 001 版数を001とする  by 大谷
'************************************************************************

	'HTML作成
	%>
	<% if (Request("hidUpFlg") = "3") then %>
		<BODY onload="parent.fraKensaku.document.frmKensaku.submit();">
	<% else %>
		<BODY onload="CommandRedrawNone();parent.fraKensaku.document.frmKensaku.hidUpFlg.value=0;">
	<% end if%>
	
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


Function afNoSelectSet(apstrSel)
'************************************************************************
'*  関数名      : Function afNoSelectSet()
'*  版数        : 001
'*  機能概要    : 
'*  引数        : apstrSel
'*  戻り値      : apstrSelがNOSELECTの時、0を返却、そうでないときそのまま返却
'*  備考        :
'*  更新履歴    : 2000/12/01 Ver 001 版数を001とする  by 大谷
'************************************************************************

	if (apstrSel = "NOSELECT") then
		afNoSelectSet = 0
	else
		afNoSelectSet = apstrSel
	end if

End Function
%>
<%
function afHattyubunruiTenpoDelTaisyo()
'************************************************************************
'*  関数名　　: function afHattyubunruiTenpoDelTaisyo() 
'*  機能概要　: 発注分類管理対象企業判断
'*  引数　　　: 無し
'*  戻り値　　: True: 正常 False: 異常
'*  備考　　　:
'*  更新履歴　: Rev 12.7.24 新規作成 by tamura
'************************************************************************
Dim xResultFlg
Dim xTblData()
Dim xTotalData

	afHattyubunruiTenpoDelTaisyo = False

	'SQL文作成

	xStr ="SELECT 企業CD "
	xStr = xStr & " FROM MNT_発注分類管理 "
	xStr = xStr & " where 企業CD =" & aglngKigyoCd


	'検索データの取得
	xResultFlg = cfMkArraySearchData(xStr,xTotalData,xTblData,false)
	select case xResultFlg
	case SQL_DATA_NONE,SQL_DATA_DEL
	'データ無し処理 
	case SQL_NG
	'エラー
		call csOutputLogTxt(Err.Number, "afHattyubunruiTenpoDelTaisyo(meisai.asp):" & Err.Description & "【SQL】" & xStr, "Error", "gmf260")
		call asMsgHTML("データベースエラー(管理者に問い合わせてください)","")
		Exit Function
	case else
		agintHattyubunruiDelTenpoFlg = 1
	end select	
	
	afHattyubunruiTenpoDelTaisyo = true

	Exit Function
End function
%>