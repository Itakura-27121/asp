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
'*  版数            : 004
'*  機能概要        : 仕分グループ設定マスタの明細画面を作成
'*  備考            :
'*  更新履歴　      : 2009/02/09 Ver 001 版数を001とする  by 東嶋
'************************************************************************
'Const CON_DEBUG="Debug"
Const CON_DEBUG=""

%>

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = Master_StyleSheet %>">
<title>仕分グループ設定マスタ</title>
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
		frmMeisai.hidmeisaiFlg.value=1;
	}else{
		//未選択分 → 選択分
		frmMeisai.hidPhase.value=5;
		frmMeisai.hidBtnMode.value="選択分";
		frmMeisai.hidmeisaiFlg.value=1;
	}
	
	frmMeisai.hidKensakuHoukou.value=0;
	frmMeisai.hidRcdNumber.value=0;
	frmMeisai.submit();
}

function afUpdateMsg()
{
	frmMeisai.hidUpFlg.value=2;
	parent.fraKensaku.document.frmKensaku.hidUpFlg.value=0;
	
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
	frmMeisai.submit();
}

//検索実行後のコマンド画面の変更処理(検索データ有り)
function CommandRedrawOK()
{
	//parent.fraCommand.location.href="command.asp?hidCommandPhase=1";
	parent.fraCommand.location.href="command.asp?hidCommandPhase=1&hidSentakuEigyoCD=<%=request("aglngEigyoCd")%>";
}
//検索実行後のコマンド画面の変更処理(検索データ無し)
function CommandRedrawNone()
{
	parent.fraCommand.location.href="command.asp";
}
-->
</SCRIPT>

<%
Const IDX_WORK_SESSIONID  = 0	'SESSIONID
Const IDX_WORK_CREATEDATE = 1	'作成日時
Const IDX_WORK_SHIIRECD   = 2	'仕入先CD
Const IDX_WORK_KIGYOCD    = 3	'企業CD 営業所

Const IDX_WORK_TENPOCD    = 4	'店舗CD 仕分ｸﾞﾙｰﾌﾟ
Const IDX_WORK_SHOKUZAICD = 5	'食材CD
Const IDX_WORK_SHOKUZAINM = 6	'食材名称
Const IDX_WORK_YUSENJUNI  = 7	'優先順位
Const IDX_WORK_KIKAKU     = 8	'規格
Const IDX_WORK_SENTAKU    = 9	'選択

Const IDX_WORK_SHIIRENM   = 0	'仕入先名称
Const IDX_WORK_STARTDATE  = 0	'取扱開始日
Const IDX_WORK_ENDDATE    = 0	'取扱終了日
Const IDX_WORK_NEWYUSEN   = 0	'新優先順位
Const IDX_WORK_DBUNRUICD  = 0	'大分類CD
Const IDX_WORK_DBUNRUINM  = 0	'大分類名称
Const IDX_WORK_HBUNRUICD  = 0	'発注分類CD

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
dim aglngEigyoCd        '営業所ｺｰﾄﾞ保持
dim aglngRecCnt
dim xCuntWk				'同一レコード件数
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
'*  更新履歴　  : 2009/02/09 Ver 001 版数を001とする  by 東嶋
'************************************************************************
	
	'セッションチェック
	if not cfSessionChk then exit sub
	
	'ﾃﾞﾊﾞｯｸﾞ
	call csOutputLogTxt(err.number, "処理開始", CON_DEBUG,"gmfg10")

	'DB接続
	call cfConnectDatabase	
	'ﾃﾞﾊﾞｯｸﾞ
	call csOutputLogTxt(err.number, "DB接続:" & err.Description, CON_DEBUG,"gmfg10")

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
	
		aglngKigyoCd = Request("hidKigyoCd")'request("aglngEigyoCd")					'企業CD
		agintShiiresaki = Request("hidKigyoCd")					'仕入先CD
		aglngEigyoCd= request("aglngEigyoCd")
		agintTenpoKbn = 0
		agintHaisoKbn=0
		'ﾃﾞﾊﾞｯｸﾞ
		call csOutputLogTxt(err.number, "仕入先起動", CON_DEBUG,"gmfg10")


		agintShokuzaiCD_F  = trim(Request("txtShokuzaiCD_F")) 		'食材CD：開始 → 追加

		agintShokuzaiCD_T  = trim(Request("txtShokuzaiCD_T"))		'食材CD：終了 → 追加
	agintShokuzaiNM  = trim(Request("txtShokuzaiNM"))				'食材名： → 追加

	aglngTenpoCd = Request("selTenpoList")					'店舗コードor業態CD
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
	'if (agintKensakuHoko = "0") and ((agintPhase <= "1") or (agintPhase = "4")) then
	'	if not (afCreateWkData()) then 	exit sub
	'end if
	
	if Request("hidFirstFlg") = "0" then
		if not (afCreateWkData()) then 	exit sub
		agintBtnAllFlg  = Request("hidPhase")				'全件ボタンフラグ
	end if
	
	select case Request("hidUpFlg")
	'◆初期表示・前へ、次へボタンで更新なし
	case "0"
		'ﾃﾞﾊﾞｯｸﾞ
		call csOutputLogTxt(err.number, "データ取得:afGetData", CON_DEBUG,"gmfg10")
		'明細表示
		call afGetData

	
	'◆前へ・次へボタンで更新あり	
	case "1"
		'ﾃﾞﾊﾞｯｸﾞ
		call csOutputLogTxt(err.number, "WKデータ更新:afWkUpdate", CON_DEBUG,"gmfg10")
		'①WKデータ更新
		if not (afWkUpdate()) then exit sub
		'②明細表示
		call afGetData
		
	
	'◆更新ボタン
	case "2"
		'ﾃﾞﾊﾞｯｸﾞ
		call csOutputLogTxt(err.number, "WKデータ更新:afWkUpdate", CON_DEBUG,"gmfg10")
		'①WKデータ更新
		if not (afWkUpdate()) then exit sub
		'ﾃﾞﾊﾞｯｸﾞ
		call csOutputLogTxt(err.number, "データ更新:afUpdate", CON_DEBUG,"gmfg10")
		'②マスタにデータ更新
		if not (afUpdate()) then exit sub
		'③更新終了のHTML表示
		call asMsgHTML("更新が終了しました","")

	
	'◆更新後、検索実行
	case "3"
		'ﾃﾞﾊﾞｯｸﾞ
		call csOutputLogTxt(err.number, "WKデータ更新:afWkUpdate", CON_DEBUG,"gmfg10")
		'①WKデータ更新
		if not (afWkUpdate()) then exit sub
		'ﾃﾞﾊﾞｯｸﾞ
		call csOutputLogTxt(err.number, "データ更新:afUpdate", CON_DEBUG,"gmfg10")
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
'*  更新履歴　  : 2009/02/09 Ver 001 版数を001とする  by 東嶋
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
	If agintResultFlg=BUTTON_NEXT Or agintResultFlg=BUTTON_NONE Then
		xVisibleBtnPrev = "hidden"
	Else
		xVisibleBtnPrev = "visible"
	End If
	If agintResultFlg=BUTTON_BACK Or agintResultFlg=BUTTON_NONE Then
		xVisibleBtnNext = "hidden"
	Else
		xVisibleBtnNext = "visible"
	End If
	
	'ﾃﾞﾊﾞｯｸﾞ
	call csOutputLogTxt(err.number, "明細表示:asEditHTML", CON_DEBUG,"gmfg10")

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
	frmMeisai.hidKensakuHoukou.value=1;
	frmMeisai.hidPhase.value=<% = agintPhase %>;
	frmMeisai.hidRcdNumber.value=<% = agintHyojiKensu%> * (xNum - 2);
	frmMeisai.submit();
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
	if (<%=request("aglngEigyoCd")%> == '9999' && <%=Session("Wk_BrcCd")%> != '0') {
	} else {
		frmMeisai.hidUpFlg.value=1;
		parent.fraKensaku.document.frmKensaku.hidUpFlg.value=1;
	}
}
-->
</script>
<body onload="<% =xstrOnloadAction %>">
	<center>
	<form action="meisai.asp" method="post" name="frmMeisai" target="fraMeisai" onsubmit="return false">
	<!--ボタン・件数部-->
	<table WIDTH="740px" ALIGN="center" BORDER="0" CELLSPACING="0" CELLPADDING="0">
	<tr>
		<td WIDTH="24%" ALIGN="center"></td>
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
	<table width="740px" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="0" 
	 BORDERCOLOR="<% = MASTER_TABLE_BORDERCOLOR %>"
	 BORDERCOLORDARK="<% = MASTER_TABLE_BORDERCOLORDARK %>"
	 BORDERCOLORLIGHT="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
	<tr HEIGHT="20px" BGCOLOR="<% = MASTER_TABLE_TITLE %>">
		
		<td WIDTH="18%" ALIGN="center"><font color="white">食材コード</font></td>
		<td WIDTH="47%" ALIGN="center"><font color="white">食材名</font></td>
		<td WIDTH="23%" ALIGN="center"><font color="white">規格</font></td>
		<td WIDTH="4%" ALIGN="center"><font color="white">選択</font></td>
		<td WIDTH="7%" ALIGN="center"><font color="white">優先順位</font></td>
	</tr>
<%
	'取得レコード分のHTML出力
	For xIdx = 0 To agRecCnt
		xBgColor = MASTER_TABLE_FIELD
		'食材名
		'If Left(Trim(agvalTblData(IDX_WORK_ENDDATE,xIdx)),4) = "9999" Then
		
			xShokuzaiNm = cfSetSpace(agvalTblData(IDX_WORK_SHOKUZAINM,xIdx))
			
		'Else
		'	xShokuzaiNm = "[終売日：" & Mid(agvalTblData(IDX_WORK_ENDDATE,xIdx),6) & "] " _
		'				& cfSetSpace(agvalTblData(IDX_WORK_SHOKUZAINM,xIdx))
			'取扱終了日が過ぎている場合は灰色
		'	If agvalTblData(IDX_WORK_ENDDATE,xIdx) < xstrSystemDate Then
		'		xBgColor = "DarkGray"
		'	End If
		'End If
		'選択
		xSentakuName = "chkSentaku" & xIdx
		If agvalTblData(IDX_WORK_SENTAKU,xIdx) = "0" Then
			xSentakuChecked = ""
		Else
			xSentakuChecked = " checked"
		End If
		'優先順位
		xYusenName = "txtJuni" & xIdx
		'If agvalTblData(IDX_WORK_NEWYUSEN,xIdx) = "9999" Then
		'	xYusenValue = ""
		'Else
			if agvalTblData(IDX_WORK_YUSENJUNI,xIdx) = "9999" then 
				xYusenValue = null 
			else 
				xYusenValue = agvalTblData(IDX_WORK_YUSENJUNI,xIdx)
			end if
		'End If
%>	<tr HEIGHT="23px" BGCOLOR="<% = xBgColor %>">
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
		<!--優先順位-->
		<% IF xIdx <> agRecCnt then %>
			<% iF agvalTblData(IDX_WORK_SHOKUZAICD,xIdx  ) = agvalTblData(IDX_WORK_SHOKUZAICD,xIdx + 1) And xCuntWk = 0  then %>
			<% 
				if xIdx + 1 = agRecCnt then
					xCuntWk = 2
				else
					xCuntWk = 1
					DO until agvalTblData(IDX_WORK_SHOKUZAICD,xIdx + 1) <> agvalTblData(IDX_WORK_SHOKUZAICD,xIdx + xCuntWk)
						xCuntWk = xCuntWk + 1
						if (xCuntWk + xIdx) > agRecCnt then
							'xCuntWk = xCuntWk + 1
							exit do
						end if
					Loop       
				end if
			%>
				<td rowspan="<% = xCuntWk %>" align="center">
						<INPUT type="checkbox" name="<% =xSentakuName %>" value="1" onclick="setChanged();"<% =xSentakuChecked %>>
				</td>
				
				<!--優先順位-->
				<td rowspan="<% = xCuntWk %>" align="center">
					<INPUT type="text" name="<% =xYusenName %>" value="<% =xYusenValue %>" maxlength="4"
					 style="WIDTH:60px;text-align:right" onchange="setChanged();">
				</td>	
							
			<% ELSE %>
				
				<% IF xIdx <> 0 then	'最初のレコードかチェック　%> 
						<% iF agvalTblData(IDX_WORK_SHOKUZAICD,xIdx - 1 ) = agvalTblData(IDX_WORK_SHOKUZAICD,xIdx) then %>
								<INPUT type="hidden" name="<% =xYusenName %>" value="<% =xYusenValue %>" maxlength="4"
								 style="WIDTH:60px;text-align:right" onchange="setChanged();">
								<% iF agvalTblData(IDX_WORK_SHOKUZAICD,xIdx ) <> agvalTblData(IDX_WORK_SHOKUZAICD,xIdx + 1) then  %>
								<% xCuntWk = 0 %>
								<% end if %>
						<% ELSE			'最初のレコード以外 %>
							<td  align="center">
								<INPUT type="checkbox" name="<% =xSentakuName %>" value="1" onclick="setChanged();"<% =xSentakuChecked %>>
							</td>
							
							<!--優先順位-->
							<td align="center">
								<INPUT type="text" name="<% =xYusenName %>" value="<% =xYusenValue %>" maxlength="4"
								 style="WIDTH:60px;text-align:right" onchange="setChanged();">
							</td>
							<% xCuntWk = 0 %>
						<% END IF %>
				<% ELSE 		'最初のレコード %>
						<td  align="center">
								<INPUT type="checkbox" name="<% =xSentakuName %>" value="1" onclick="setChanged();"<% =xSentakuChecked %>>
						</td>
						
						<!--優先順位-->
						<td align="center">
							<INPUT type="text" name="<% =xYusenName %>" value="<% =xYusenValue %>" maxlength="4"
							 style="WIDTH:60px;text-align:right" onchange="setChanged();">
						</td>						
						<% xCuntWk = 0 %>
				<% END IF %>
				
			<% END IF %>
			
		<% ELSE %>
			<% IF xIdx <> 0 then	'最初のレコードかチェック　%> 
				<% iF agvalTblData(IDX_WORK_SHOKUZAICD,xIdx - 1 ) = agvalTblData(IDX_WORK_SHOKUZAICD,xIdx) then %>
				<INPUT type="hidden" name="<% =xYusenName %>" value="<% =xYusenValue %>" maxlength="4"
				style="WIDTH:60px;text-align:right" onchange="setChanged();">
				<% xCuntWk = 0 %>
			
				<% else %>

					<td  align="center">
							<INPUT type="checkbox" name="<% =xSentakuName %>" value="1" onclick="setChanged();"<% =xSentakuChecked %>>
					</td>
				
					<!--優先順位-->
					<td align="center">
						<INPUT type="text" name="<% =xYusenName %>" value="<% =xYusenValue %>" maxlength="4"
						 style="WIDTH:60px;text-align:right" onchange="setChanged();">
					</td>
				<% end if %>
			<% else %>
				<td  align="center">
						<INPUT type="checkbox" name="<% =xSentakuName %>" value="1" onclick="setChanged();"<% =xSentakuChecked %>>
				</td>
				
				<!--優先順位-->
				<td align="center">
					<INPUT type="text" name="<% =xYusenName %>" value="<% =xYusenValue %>" maxlength="4"
					style="WIDTH:60px;text-align:right" onchange="setChanged();">
				</td>			
			<% end if %>
		<% END if %>
	</tr>
<%
	Next
%>
	</table>
	
	<INPUT type="hidden" name="hidKigyoCd" value=<% = aglngKigyoCd %>>				<!--企業CD-->
	<INPUT type="hidden" name="hidUserId"  value=<% = agstrUserId %>>				<!--ﾕｰｻﾞｰID-->
	
	<INPUT type="hidden" name="selKensu"	 value=<% = agintHyojiKensu %>>			<!--表示件数-->
	<INPUT type="hidden" name="selTenpoList" value=<% = aglngTenpoCd %>>			<!--店舗CD OR 業態CD-->
	<INPUT type="hidden" name="selHacchu"	 value=<% = agintHacchu %>>				<!--発注分類CD-->
	<INPUT type="hidden" name="selDaibunrui" value=<% = agintDaibunrui %>>			<!--大分類CD-->
	<INPUT type="hidden" name="selShiire"	 value=<% = agintShiiresaki %>>			<!--仕入先CD-->
	
	<INPUT type="hidden" name="hidmeisaiFlg" value=0>					<!--ﾌｪｲｽﾞ-->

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
	<INPUT type="hidden" name="aglngEigyoCd" value="<%=aglngEigyoCd%>">				<!--検索条件-->
	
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
'*  更新履歴　  : 2009/02/09 Ver 001 版数を001とする  by 東嶋
'************************************************************************
Dim xSql
Dim xTable
Dim xView
Dim xField
Dim xCnt

'Dim apobjCommand		'ｺﾏﾝﾄﾞ


'ｴﾗｰ時も次のｽﾃｯﾌﾟへ進む
On Error Resume Next

	'ﾃﾞﾊﾞｯｸﾞ
	call csOutputLogTxt(err.number, "WK作成:afCreateWkData", CON_DEBUG,"gmfg10")
	
	afCreateWkData=false
	

	agstrSysDate	= cfSetDatetime()	

	objConn.Begintrans


	xsql = 	"INSERT INTO WM_仕分ｸﾞﾙｰﾌﾟ設定 ( "
	xsql = xsql & " SESSIONID "
	xsql = xsql & " , 作成日時"
	xsql = xsql & " , 仕入先CD"
	xsql = xsql & " , 営業所CD"
	xsql = xsql & " , 仕分ｸﾞﾙｰﾌﾟCD"
	xsql = xsql & " , 食材CD"
	xsql = xsql & " , 食材名称"
	xsql = xsql & " , 優先順位"
	xsql = xsql & " , 規格"
	xsql = xsql & " , 選択 ) " 
	xsql = xsql & " "
	
	xSql = xSql & " SELECT" 
	xSql = xSql & " '" & agstrSessionID & "' as SESSIONID"
	xSql = xSql & " ,'" & agstrSysDate & "' as 作成日時"
	xSql = xSql & " ,WK_食材情報.業者CD "
	xSql = xSql & " ," & aglngEigyoCd & " as 営業所CD " 
	xSql = xSql & " ," & aglngTenpoCd & " as 仕分ｸﾞﾙｰﾌﾟCD " 
	xSql = xSql & " ,WK_食材情報.業者食材CD "
	xSql = xSql & " ,WK_食材情報.業者食材名称 "
	'xSql = xSql & " ,'食材名称' "
	xSql = xSql & " ,WK_食材情報.優先順位 "
	xSql = xSql & " ,WK_食材情報.規格 "
	xSql = xSql & " ,WK_食材情報.選択 " 
	
	'***************  WK_食材情報 ﾃｰﾌﾞﾙ作成
	xSql = xSql & " FROM (SELECT "
	xSql = xSql & " M_業者企業食材.業者CD, "
	xSql = xSql & " M_業者企業食材.業者食材CD, "
	xSql = xSql & " M_業者企業食材.業者食材名称, "
	xSql = xSql & " (CASE WHEN M_業者企業食材.規格 IS NULL THEN ' ' ELSE M_業者企業食材.規格 END) AS 規格, "
	xSql = xSql & " (CASE WHEN M_仕分ｸﾞﾙｰﾌﾟ設定.仕分ｸﾞﾙｰﾌﾟCD IS null THEN 0 ELSE 1 END) AS 選択, "
	xSql = xSql & " M_仕分ｸﾞﾙｰﾌﾟ設定.優先順位 "
	xSql = xSql & " 	FROM M_業者企業食材 "
	xSql = xSql & " LEFT JOIN ( "
	
	xSql = xSql & " SELECT M_仕分ｸﾞﾙｰﾌﾟ設定.仕入先CD, M_仕分ｸﾞﾙｰﾌﾟ設定.営業所CD, M_仕分ｸﾞﾙｰﾌﾟ設定.仕分ｸﾞﾙｰﾌﾟCD, M_仕分ｸﾞﾙｰﾌﾟ設定.食材CD, M_仕分ｸﾞﾙｰﾌﾟ設定.優先順位 "
	xSql = xSql & " FROM M_仕分ｸﾞﾙｰﾌﾟ設定 "
	xSql = xSql & " WHERE M_仕分ｸﾞﾙｰﾌﾟ設定.仕入先CD=" & agintShiiresaki & " AND M_仕分ｸﾞﾙｰﾌﾟ設定.営業所CD=" & aglngEigyoCd & " AND M_仕分ｸﾞﾙｰﾌﾟ設定.仕分ｸﾞﾙｰﾌﾟCD=" & aglngTenpoCd & " "

	
	xSql = xSql & " ) as M_仕分ｸﾞﾙｰﾌﾟ設定 "
	xSql = xSql & " ON "
	xSql = xSql & " (M_業者企業食材.業者食材CD = M_仕分ｸﾞﾙｰﾌﾟ設定.食材CD) "
	xSql = xSql & " AND (M_業者企業食材.業者CD = M_仕分ｸﾞﾙｰﾌﾟ設定.仕入先CD) "

	xSql = xSql & " WHERE 業者CD=" & agintShiiresaki
	xsql = xsql & " AND (M_仕分ｸﾞﾙｰﾌﾟ設定.仕分ｸﾞﾙｰﾌﾟCD=" & aglngTenpoCd & " or M_仕分ｸﾞﾙｰﾌﾟ設定.仕分ｸﾞﾙｰﾌﾟCD is null) "
	
	
	if left(agstrTaisyoDate,1)<>"0" then
		xSql = xSql & " AND 修正日付 >='" & agstrTaisyoDate & "'"

	end if
	if agintShokuzaiCD_F<>"" then
		xSql = xSql & " AND	業者食材CD >='" & agintShokuzaiCD_F & "'"
	end if
	if agintShokuzaiCD_T<>"" then
		xSql = xSql & " AND 業者食材CD <='" & agintShokuzaiCD_T & "'"
	end if
	if agintShokuzaiNM<>"" then
		xSql = xSql & " AND 業者食材名称 Like '%" & agintShokuzaiNM & "%'"
	end if
	select case agintDispExpire
	case "0"
		xSql = xSql & " AND (取扱開始日 <='" & LEFT(agstrSysDate,10) & "' AND 取扱終了日 >='" & LEFT(agstrSysDate,10) & "')"
	case "2"
		xSql = xSql & " AND (取扱終了日 <'" & LEFT(agstrSysDate,10) & "')"
	case else
	end select

	xSql = xSql & " GROUP BY 業者CD, 業者食材CD, 業者食材名称, 規格, 仕分ｸﾞﾙｰﾌﾟCD, 優先順位  ) as WK_食材情報 "
	'xSql = xSql & " ORDER BY M_業者企業食材.業者CD, M_業者企業食材.業者食材CD ) as WK_食材情報"
	'*************
			'call asMsgHTML("データ取得に失敗しました" & xSql,"")

	xCnt=0
	objconn.execute xSql,xCnt
	
	if err<>0 then
		objConn.RollbackTrans
		call csOutputLogTxt(err.number, "afCreateWkData:" & err.Description, "Error","gmfg10")
		Call csInsLog(0,xSql,xCnt,ERR,ERR.DESCRIPTION,FALSE)
		call asMsgHTML("データ取得に失敗しました","")
		exit function
	end if

	objConn.CommitTrans	
	
	if xCnt=0 then
		call asMsgHTML("検索データはありませんでした","")
		exit function
	end if
	

	afCreateWkData=true
	
End Function


Sub afGetData()
'************************************************************************
'*  関数名      : Sub afGetData()
'*  版数        : 001
'*  機能概要    : 企業食材マスタよりデータ取得
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴  　: 2009/02/09 Ver 001 版数を001とする  by 東嶋
'************************************************************************


	'検索開始レコード位置設定 
	agintRcdCnt = 0
	
	agstrSQL = "SELECT SESSIONID, 作成日時, 仕入先CD, 営業所CD, 仕分ｸﾞﾙｰﾌﾟCD, 食材CD, 食材名称, 優先順位, 規格, 選択" 
	agstrSQL = agstrSQL & " "
	agstrSQL = agstrSQL & "FROM WM_仕分ｸﾞﾙｰﾌﾟ設定 WITH (NOLOCK)"
	agstrSQL = agstrSQL & " " 
	agstrSQL = agstrSQL & "WHERE SESSIONID ='" & agstrSessionID & "'"
	agstrSQL = agstrSQL & " AND 作成日時 = '" & agstrSysDate & "'"
	agstrSQL = agstrSQL & " AND 営業所CD = " & aglngEigyoCd 
	'agstrSQL = agstrSQL & " AND 仕分ｸﾞﾙｰﾌﾟCD = " & aglngTenpoCd 

	
	
	select case agintPhase

	case "1"
		agstrSQL = agstrSQL & " AND 選択 = 1"
		agstrSQL = agstrSQL & " ORDER BY 優先順位,食材CD"
	case "2"
	'選択分
		agstrSQL = agstrSQL & " AND 選択 = 1"
		agstrSQL = agstrSQL & " ORDER BY 優先順位,食材CD"
	case "4"
	'未選択のみ表示・未選択
		agstrSQL = agstrSQL & " AND 選択 = 0"
		agstrSQL = agstrSQL & " ORDER BY 食材CD"
	case "5"
	'未選択のみ表示・未選択
		agstrSQL = agstrSQL & " AND 選択 = 0" 
		agstrSQL = agstrSQL & " ORDER BY 食材CD"
	case else
	'検索・全件
		'agstrSQL = agstrSQL & " AND 検索ﾌﾗｸﾞ = 1" 
		agstrSQL = agstrSQL & " ORDER BY 食材CD"
	end select
	

	'Response.Write "<!--" & agstrSQL & "-->" & vbCRLF
	'検索データの取得
	'cfMkSearchTbl(SQL文、検索方向、表示件数、検索開始レコード位置、検索結果レコード数、結果格納配列、データベース接続解除）
	agintResultFlg = cfMkSearchTbl(agstrSQL,agintKensakuHoko,agintHyojiKensu,agintRcdNum,agintRcdCnt,agvalTblData,false)
	
	select case agintResultFlg
	'データ無し処理
	case SQL_DATA_NONE
		if Request("hidmeisaiFlg") <> 1  then
					agRecCnt=-1
					call asMsgHTML("検索データはありませんでした","")
		else
					agRecCnt=-1
					call asEditHTML
		end if
	
	'他ユーザからのデータ削除時の処理
	case SQL_DATA_DEL
		call asMsgHTML("ユーザによりデータが削除されています。","検索をやり直してください。")

	case SQL_NG
		call csOutputLogTxt(err.number, err.Description, "Error","gmfg10")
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
'*  更新履歴　  : 2009/02/09 Ver 001 版数を001とする  by 東嶋
'************************************************************************
Dim xSql	
Dim xIdx
Dim xCnt

dim xSVNoSyoku 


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
	
	
	xSVNoSyoku = ""
	for xIdx=0 to xCnt
	
		if xSVNoSyoku <> Request("hidShokuzaiCd" & xIdx) then
		
			xSql = "UPDATE WM_仕分ｸﾞﾙｰﾌﾟ設定 SET"
			if Request("txtJuni" & xIdx)="0" or Request("txtJuni" & xIdx)="" then
				xSql = xSql & " 優先順位=9999" 
			else
				xSql = xSql & " 優先順位=" & Request("txtJuni" & xIdx)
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
			xSql = xSql &   " AND 仕入先CD = " & aglngKigyoCd
			xSql = xSql &   " AND 営業所CD = " & aglngEigyoCd
			xSql = xSql &   " AND 仕分ｸﾞﾙｰﾌﾟCD = " & aglngTenpoCd
			xSql = xSql &   " AND 食材CD = '" & Request("hidShokuzaiCd" & xIdx) & "'"
		
			objconn.execute xSql,aglngRecCnt
		
			if err<>0 then
				objConn.RollbackTrans
				call csOutputLogTxt(err.number, "afWkUpdate:" & err.Description, "Error","gmfg10")
				call asMsgHTML("WK更新に失敗しました","")
				exit function
			end if
			
			xSVNoSyoku = Request("hidShokuzaiCd" & xIdx)
			
		end if
	next	
	
	objConn.CommitTrans
	
	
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
'*  更新履歴　  : 2009/02/09 Ver 001 版数を001とする  by 東嶋
'************************************************************************
Dim xSql
Dim xTable
Dim xField
'Dim apobjCommand		'ｺﾏﾝﾄﾞ

'ｴﾗｰ時も次のｽﾃｯﾌﾟへ進む
On Error Resume Next
	
	afUpdate=false

	xTable="M_仕分ｸﾞﾙｰﾌﾟ設定"
	xField="営業所CD"
	

	objconn.BeginTrans
	
	xSql = "DELETE " & xTable
	xSql = xSql & " FROM " & xTable
	xSql = xSql & " INNER JOIN"
	xSql = xSql &         " (SELECT * FROM WM_仕分ｸﾞﾙｰﾌﾟ設定 "
	xSql = xSql &          " WHERE SESSIONID = '" & agstrSessionID & "'"
	xSql = xSql &            " AND 作成日時 = '" & agstrSysDate & "'"
	xSql = xSql &            " AND 仕入先CD = " & agintShiiresaki
	xSql = xSql &            " AND 営業所CD = " & aglngEigyoCd
	xSql = xSql &            " AND 仕分ｸﾞﾙｰﾌﾟCD = " & aglngTenpoCd & ") TMP_仕分ｸﾞﾙｰﾌﾟ設定"
	xSql = xSql &  " ON " & xTable & ".仕入先CD=TMP_仕分ｸﾞﾙｰﾌﾟ設定.仕入先CD" 
	xSql = xSql & " AND " & xTable & ".営業所CD=TMP_仕分ｸﾞﾙｰﾌﾟ設定.営業所CD"
	xSql = xSql & " AND " & xTable & ".仕分ｸﾞﾙｰﾌﾟCD=TMP_仕分ｸﾞﾙｰﾌﾟ設定.仕分ｸﾞﾙｰﾌﾟCD"
	xSql = xSql & " AND " & xTable & ".食材CD=TMP_仕分ｸﾞﾙｰﾌﾟ設定.食材CD"

	objconn.execute xSql,aglngRecCnt
	'call asMsgHTML("更新に失敗しました",xSql)
	if err<>0 then
		objConn.RollbackTrans
		call csOutputLogTxt(err.number, "afUpdate(DELETE):" & err.Description, "Error","gmfg10")
		Call csInsLog(1,xSql,aglngRecCnt,ERR,ERR.DESCRIPTION,FALSE)
		call asMsgHTML("更新に失敗しました","")
		exit function
	end if
	
	Call csInsLog(1,xSql,aglngRecCnt,ERR,ERR.DESCRIPTION,FALSE)
	
	xSql = "INSERT INTO " & xTable & "(" 
	xSql = xSql & " 仕入先CD" 
	xSql = xSql & ",営業所CD" 
	xSql = xSql & ",仕分ｸﾞﾙｰﾌﾟCD"
	xSql = xSql & ",食材CD" 
	xSql = xSql & ",優先順位" 
	xSql = xSql & ",ﾕｰｻﾞID" 
	xSql = xSql & ",更新日付)"
	xSql = xSql & " SELECT" 
	xSql = xSql & " 仕入先CD"
	xSql = xSql & ",営業所CD"
	xSql = xSql & ",仕分ｸﾞﾙｰﾌﾟCD" 
	xSql = xSql & ",食材CD"
	xSql = xSql & ",優先順位"
	xSql = xSql & ",'" & agstrUserId & "'"
	xSql = xSql & ",'" & agstrSysDate & "'"
	xSql = xSql & " FROM WM_仕分ｸﾞﾙｰﾌﾟ設定 "
	xSql = xSql & " WHERE SESSIONID = '" & agstrSessionID & "'"
	xSql = xSql &   " AND 作成日時 = '" & agstrSysDate & "'"
	xSql = xSql &   " AND 仕入先CD = " & agintShiiresaki
	xSql = xSql &   " AND 営業所CD = " & aglngEigyoCd
	xSql = xSql &   " AND 仕分ｸﾞﾙｰﾌﾟCD = " & aglngTenpoCd 
	xSql = xSql &   " AND 選択=1"
	xsql = xsql &   " GROUP BY WM_仕分ｸﾞﾙｰﾌﾟ設定.仕入先CD, WM_仕分ｸﾞﾙｰﾌﾟ設定.営業所CD, "
	xsql = xsql &   " WM_仕分ｸﾞﾙｰﾌﾟ設定.仕分ｸﾞﾙｰﾌﾟCD, WM_仕分ｸﾞﾙｰﾌﾟ設定.食材CD, WM_仕分ｸﾞﾙｰﾌﾟ設定.優先順位 "
	objconn.execute xSql,aglngRecCnt
	
	if err<>0 then
		objConn.RollbackTrans
		call csOutputLogTxt(err.number, "afUpdate(INSERT):" & err.Description, "Error","gmfg10")
		Call csInsLog(1,xSql,aglngRecCnt,ERR,ERR.DESCRIPTION,FALSE)
		call asMsgHTML("更新に失敗しました","")
		exit function
	end if
	
	Call csInsLog(1,xSql,aglngRecCnt,ERR,ERR.DESCRIPTION,FALSE)

		
	objConn.CommitTrans
		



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
'*  更新履歴　  : 2009/02/09 Ver 001 版数を001とする  by 東嶋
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
'*  更新履歴　  : 2009/02/09 Ver 001 版数を001とする  by 東嶋
'************************************************************************

	if (apstrSel = "NOSELECT") then
		afNoSelectSet = 0
	else
		afNoSelectSet = apstrSel
	end if

End Function
%>
