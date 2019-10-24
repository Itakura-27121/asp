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
'*  ファイル名　  : meisai.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 食材一覧画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2011/06/20 rev 11.6.20 新規作成 山村
'************************************************************************
Const CON_DEBUG=""
%>

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = Master_StyleSheet %>">
<title>取扱商品グループ設定マスタ</title>
<script Language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
	history.forward();
//-->
</script>
</head>

<script Language="JavaScript">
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
	parent.fraCommand.document.imgKensaku.disabled=true;
	parent.fraCommand.document.imgKensaku.src="../images/kensakukaishi_disable.gif";
	parent.fraCommand.document.imgKoushin.disabled=true;
	parent.fraCommand.document.imgKoushin.src="../images/Koushin_disable.gif";
	parent.fraCommand.document.imgSentaku.disabled=true;
	parent.fraCommand.document.imgSentaku.src="images/sentakunomihyoji_disable.gif";
	parent.fraCommand.document.imgMisentaku.disabled=true;
	parent.fraCommand.document.imgMisentaku.src="images/misettei_disable.gif";
	frmMeisai.submit();
}

//検索実行後のコマンド画面の変更処理(検索データ有り)
function CommandRedrawOK()
{
	parent.fraCommand.location.href="command.asp?hidCommandPhase=1&selCenterList=<%=clng(Right(Request("selCenterList"),4))%>";
}
//検索実行後のコマンド画面の変更処理(検索データ無し)
function CommandRedrawNone()
{
	parent.fraCommand.location.href="command.asp";
}
-->
</script>

<%
Const IDX_WORK_SESSIONID  = 0	'SESSIONID
Const IDX_WORK_CREATEDATE = 1	'作成日時
Const IDX_WORK_SHIIRECD   = 2	'仕入先CD
Const IDX_WORK_KIGYOCD    = 3	'企業CD 営業所

Const IDX_WORK_TENPOCD    = 4	'店舗CD 仕分ｸﾞﾙｰﾌﾟ
Const IDX_WORK_SHOKUZAICD = 5	'食材CD
Const IDX_WORK_SHOKUZAINM = 6	'食材名称
'Const IDX_WORK_YUSENJUNI  = 7	'優先順位
Const IDX_WORK_KIKAKU     = 7	'規格
Const IDX_WORK_SENTAKU    = 8	'選択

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

Dim aplngShiiresakiCd		'仕入先CD
Dim aplngCenterCd		'物流ｾﾝﾀｰCD
Dim aplngGroupCd        '取扱商品ｸﾞﾙｰﾌﾟCD
Dim agstrUserId			'ﾕｰｻﾞｰID
	
Dim agintHyojiKensu		'表示件数
Dim agintShokuzaiCD_F	'食材CD：開始 → 追加
Dim agintShokuzaiCD_T	'食材CD：終了 → 追加
Dim agintShokuzaiNM		'食材名 → 追加
Dim agintPhase			'フェイズ（0:検索 1:選択のみ表示 2:選択分 3:全件 4：未選択のみ表示 5：未選択）
	
Dim agstrSysDate		'システム日付
Dim agstrSessionID		'セッションID
Dim agintBtnAllFlg		'全件ボタンフラグ	

Dim agintDispExpire		'終了分表示フラグ (0:取扱中のみ表示 1:全て表示 2:終了分のみ表示)
Dim agstrTaisyoDate		'対象日付(新規登録日)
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
	call csOutputLogTxt(err.number, "処理開始", CON_DEBUG,"gmfi30")

	'DB接続
	call cfConnectDatabase	
	'ﾃﾞﾊﾞｯｸﾞ
	call csOutputLogTxt(err.number, "DB接続:" & err.Description, CON_DEBUG,"gmfi30")

	agstrTaisyoDate = request("Taisyo_Year") & "/" & right("00" & cstr(request("Taisyo_Month")),2) & "/" & right("00" & cstr(request("Taisyo_Day")),2) & " " & "00:00:00"

	agintDispExpire = cint(request("rdoDispExpire"))					'終了分表示フラグ
	aplngShiiresakiCd = Request("hidKigyoCd")'request("aglngEigyoCd")					'企業CD

	agintShokuzaiCD_F  = trim(Request("txtShokuzaiCD_F")) 		'食材CD：開始
	agintShokuzaiCD_T  = trim(Request("txtShokuzaiCD_T"))		'食材CD：終了
	agintShokuzaiNM  = trim(Request("txtShokuzaiNM"))			'食材名： → 追加

	aplngCenterCd = clng(Right(Request("selCenterList"),4)) 	'物流ｾﾝﾀｰCD
	aplngGroupCd = clng(Request("selGroupList")) 				'取扱商品ｸﾞﾙｰﾌﾟCD
	agstrUserId  = Request("hidUserId")						'ﾕｰｻﾞｰID
	
	agintHyojiKensu = Request("selKensu")					'表示件数
	
	agintKensakuHoko = Request("hidKensakuHoukou")			'検索方向
	agintPhase		= Request("hidPhase")					'フェイズ(0:検索 1:選択のみ表示 2:選択分 3:全件 4：未選択のみ 5：未選択)
	agintRcdNum		= cint(Request("hidRcdNumber"))

	agstrSessionID	= Request("hidSessionID")				'セッションID
	agstrSysDate	= Request("hidSysDate")					'作成日付
	

	agintBtnAllFlg  = Request("hidBtnAllFlg")				'全件ボタンフラグ
	
	
	if Request("hidFirstFlg") = "0" then
		if not (afCreateWkData()) then 	exit sub
		agintBtnAllFlg  = Request("hidPhase")				'全件ボタンフラグ
	end if
	
	select case Request("hidUpFlg")
	'◆初期表示・前へ、次へボタンで更新なし
	case "0"
		'ﾃﾞﾊﾞｯｸﾞ
		call csOutputLogTxt(err.number, "データ取得:afGetData", CON_DEBUG,"gmfi30")
		'明細表示
		call afGetData

	
	'◆前へ・次へボタンで更新あり	
	case "1"
		'ﾃﾞﾊﾞｯｸﾞ
		call csOutputLogTxt(err.number, "WKデータ更新:afWkUpdate", CON_DEBUG,"gmfi30")
		'①WKデータ更新
		if not (afWkUpdate()) then exit sub
		'②明細表示
		call afGetData
		
	
	'◆更新ボタン
	case "2"
		'ﾃﾞﾊﾞｯｸﾞ
		call csOutputLogTxt(err.number, "WKデータ更新:afWkUpdate", CON_DEBUG,"gmfi30")
		'①WKデータ更新
		if not (afWkUpdate()) then exit sub
		'ﾃﾞﾊﾞｯｸﾞ
		call csOutputLogTxt(err.number, "データ更新:afUpdate", CON_DEBUG,"gmfi30")
		'②マスタにデータ更新
		if not (afUpdate()) then exit sub
		'③更新終了のHTML表示
		call asMsgHTML("更新が終了しました","")

	
	'◆更新後、検索実行
	case "3"
		'ﾃﾞﾊﾞｯｸﾞ
		call csOutputLogTxt(err.number, "WKデータ更新:afWkUpdate", CON_DEBUG,"gmfi30")
		'①WKデータ更新
		if not (afWkUpdate()) then exit sub
		'ﾃﾞﾊﾞｯｸﾞ
		call csOutputLogTxt(err.number, "データ更新:afUpdate", CON_DEBUG,"gmfi30")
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
	If agintResultFlg=BUTTON_NEXT Or agintResultFlg=BUTTON_NONE or agintResultFlg=SQL_DATA_NONE Then
		xVisibleBtnPrev = "hidden"
	Else
		xVisibleBtnPrev = "visible"
	End If
	If agintResultFlg=BUTTON_BACK Or agintResultFlg=BUTTON_NONE or agintResultFlg=SQL_DATA_NONE  Then
		xVisibleBtnNext = "hidden"
	Else
		xVisibleBtnNext = "visible"
	End If
	
	'ﾃﾞﾊﾞｯｸﾞ
	call csOutputLogTxt(err.number, "明細表示:asEditHTML", CON_DEBUG,"gmfi30")

%>
<script language="JavaScript">
<!--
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
	frmMeisai.hidKensakuHoukou.value=2;
	frmMeisai.submit();
}
//次のデータ
function moveAfter() {
	frmMeisai.hidKensakuHoukou.value=1;
	frmMeisai.submit();
}
//選択分／未選択
function changeSelect() {
	afBtnSet();
}
//全件
function changeAll() {
	frmMeisai.hidPhase.value=<%= agintBtnAllFlg %>;
	frmMeisai.hidKensakuHoukou.value=0;
	frmMeisai.hidRcdNumber.value=0;
	frmMeisai.submit();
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
	<table WIDTH="740px" ALIGN="center" BORDER="0" CELLSPACING="0" CELLPADDING="0">
	<tr>
		<td WIDTH="24%" ALIGN="center"></td>
		<td WIDTH="52%" ALIGN="center">
			<table width="100%" BORDER="0" CELLSPACING="0" CELLPADDING="1">
			<tr>
				<td width="20%" align="right">
					<input type="button" value="前のデータ" name="btnBefore" onclick="moveBefore();" style="WIDTH: 75px; visibility:<% =xVisibleBtnPrev %>">
				</td>
				<td width="60%" align="center">
					<table width="100%" BORDER="1" CELLSPACING="0" CELLPADDING="1" BORDERCOLOR="<% = MASTER_TABLE_BORDERCOLOR %>" BORDERCOLORDARK="<% = MASTER_TABLE_BORDERCOLORDARK %>" BORDERCOLORLIGHT="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
					<tr>
						<td ALIGN="center" BGCOLOR="<% = MASTER_TABLE_TITLE %>" nowrap>
							<font color="white">
								件数：<strong><% =agintRcdCnt %></strong>件（
								<select size="1" name="selPage" onchange="MovePage(this.value);" style="WIDTH: 45px">
<%
For xIdx = 1 To xPageMax
	If xIdx = xPage Then
		Response.Write "<option value=" & xIdx & " selected>" & xIdx & "</option>" 
	Else
		Response.Write "<option value=" & xIdx & ">" & xIdx & "</option>" 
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
					<input type="button" value="次のデータ" name="btnAfter" onclick="moveAfter();" style="WIDTH: 75px; visibility:<% =xVisibleBtnNext %>">
				</td>
			</tr>
			</table>
		</td>
		<td WIDTH="24%" ALIGN="left">
			<table CELLSPACING="0" CELLPADDING="1">
			<tr>
				<td>
					<!-- 選択分／未選択 -->
					<input type="button" name="btnSentaku" value="<% =Request("hidBtnMode") %>" style="width: 75px" onclick="changeSelect();">
				</td>
				<td>
					<!-- 全件 -->
					<input type="button" name="btnSentaku" value="全件" style="width: 75px" onclick="changeAll();">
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
	<table width="740px" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="0" BORDERCOLOR="<% = MASTER_TABLE_BORDERCOLOR %>" BORDERCOLORDARK="<% = MASTER_TABLE_BORDERCOLORDARK %>" BORDERCOLORLIGHT="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
	<tr HEIGHT="20px" BGCOLOR="<% = MASTER_TABLE_TITLE %>">
		
		<td WIDTH="20%" ALIGN="center"><font color="white">食材コード</font></td>
		<td WIDTH="50%" ALIGN="center"><font color="white">食材名</font></td>
		<td WIDTH="25%" ALIGN="center"><font color="white">規格</font></td>
		<td WIDTH="5%" ALIGN="center"><font color="white">選択</font></td>
	</tr>
<%
	'取得レコード分のHTML出力
	For xIdx = 0 To agRecCnt
		xBgColor = MASTER_TABLE_FIELD
		xShokuzaiNm = cfSetSpace(agvalTblData(IDX_WORK_SHOKUZAINM,xIdx))
		'選択
		xSentakuName = "chkSentaku" & xIdx
		If agvalTblData(IDX_WORK_SENTAKU,xIdx) = "0" Then
			xSentakuChecked = ""
		Else
			xSentakuChecked = " checked"
		End If
%>	<tr HEIGHT="23px" BGCOLOR="<% = xBgColor %>">
		<!--食材CD-->
		<td align="right">
			<% = agvalTblData(IDX_WORK_SHOKUZAICD,xIdx) %>
			<input type="hidden" name="hidShokuzaiCd<%=xIdx%>" value="<% = agvalTblData(IDX_WORK_SHOKUZAICD,xIdx) %>">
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
						<input type="checkbox" name="<% =xSentakuName %>" value="1" onclick="setChanged();" <% =xSentakuChecked %>>
				</td>
				
							
			<% ELSE %>
				
				<% IF xIdx <> 0 then	'最初のレコードかチェック　%> 
						<% iF agvalTblData(IDX_WORK_SHOKUZAICD,xIdx - 1 ) = agvalTblData(IDX_WORK_SHOKUZAICD,xIdx) then %>
								<% iF agvalTblData(IDX_WORK_SHOKUZAICD,xIdx ) <> agvalTblData(IDX_WORK_SHOKUZAICD,xIdx + 1) then  %>
								<% xCuntWk = 0 %>
								<% end if %>
						<% ELSE			'最初のレコード以外 %>
							<td align="center">
								<input type="checkbox" name="<% =xSentakuName %>" value="1" onclick="setChanged();" <% =xSentakuChecked %>>
							</td>
							
							<% xCuntWk = 0 %>
						<% END IF %>
				<% ELSE 		'最初のレコード %>
						<td align="center">
								<input type="checkbox" name="<% =xSentakuName %>" value="1" onclick="setChanged();" <% =xSentakuChecked %>>
						</td>
						
						<% xCuntWk = 0 %>
				<% END IF %>
				
			<% END IF %>
			
		<% ELSE %>
			<% IF xIdx <> 0 then	'最初のレコードかチェック　%> 
				<% iF agvalTblData(IDX_WORK_SHOKUZAICD,xIdx - 1 ) = agvalTblData(IDX_WORK_SHOKUZAICD,xIdx) then %>
				<% xCuntWk = 0 %>
			
				<% else %>

					<td align="center">
							<input type="checkbox" name="<% =xSentakuName %>" value="1" onclick="setChanged();" <% =xSentakuChecked %>>
					</td>
				
				<% end if %>
			<% else %>
				<td align="center">
						<input type="checkbox" name="<% =xSentakuName %>" value="1" onclick="setChanged();" <% =xSentakuChecked %>>
				</td>
				
			<% end if %>
		<% END if %>
	</tr>
<%
	Next
%>
	</table>
	
	<input type="hidden" name="hidKigyoCd" value="<% = aplngShiiresakiCd %>">				<!--企業CD-->
	<input type="hidden" name="hidUserId" value="<% = agstrUserId %>">				<!--ﾕｰｻﾞｰID-->
	
	<input type="hidden" name="selKensu" value="<% = agintHyojiKensu %>">			<!--表示件数-->
	<input type="hidden" name="selCenterList" value="<% = aplngCenterCd %>">			<!--店舗CD OR 業態CD-->
	<input type="hidden" name="selGroupList" value="<% = aplngGroupCd %>">			<!--店舗CD OR 業態CD-->
	
	<input type="hidden" name="hidmeisaiFlg" value="0">					<!--ﾌｪｲｽﾞ-->

	<input type="hidden" name="hidPhase" value="<%= agintPhase %>">					<!--ﾌｪｲｽﾞ-->
	<input type="hidden" name="hidKensakuHoukou">									<!--検索方向-->
	<input type="hidden" name="hidRcdNumber" value="<%= agintRcdNum %>">				<!--開始ﾚｺｰﾄﾞ位置-->
	<input type="hidden" name="hidUpFlg" value="0">								<!--更新ﾌﾗｸﾞ-->
	<input type="hidden" name="hidMeisaiCnt" value="<%= agRecCnt %>">					<!--明細件数-->
	<input type="hidden" name="hidBtnMode" value="<%= Request("hidBtnMode")%>">		<!--ﾎﾞﾀﾝﾓｰﾄﾞ-->
	
	<input type="hidden" name="hidSessionID" value="<%= agstrSessionID %>">			<!--ｾｯｼｮﾝID-->
	<input type="hidden" name="hidSysDate" value="<%= agstrSysDate %>">			<!--作成日付-->
	<input type="hidden" name="hidBtnAllFlg" value="<%= agintBtnAllFlg %>">			<!--全件ボタン-->
	
	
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
	call csOutputLogTxt(err.number, "WK作成:afCreateWkData", CON_DEBUG,"gmfi30")
	
	afCreateWkData=false
	
	agstrSysDate	= cfSetDatetime()	

	objConn.Begintrans

	xsql = 	"INSERT INTO WM_仕分ｸﾞﾙｰﾌﾟ設定_物流ｾﾝﾀｰ在庫 ( "
	xsql = xsql & " SESSIONID "
	xsql = xsql & " , 作成日時"
	xsql = xsql & " , 物流ｾﾝﾀｰ仕入先CD"
	xsql = xsql & " , 物流ｾﾝﾀｰCD"
	xsql = xsql & " , 仕分ｸﾞﾙｰﾌﾟCD"
	xsql = xsql & " , 食材CD"
	xsql = xsql & " , 業者食材CD"
	xsql = xsql & " , 食材名称"
'	xsql = xsql & " , 優先順位"
	xsql = xsql & " , 規格"
	xsql = xsql & " , 選択 ) " 
	xsql = xsql & " "
	
	xSql = xSql & " SELECT" 
	xSql = xSql & " '" & agstrSessionID & "' as SESSIONID"
	xSql = xSql & " ,'" & agstrSysDate & "' as 作成日時"
	xSql = xSql & " ,TBL_取扱商品.物流ｾﾝﾀｰ仕入先CD "
	xSql = xSql & " ," & aplngCenterCd  
	xSql = xSql & " ," & aplngGroupCd  
	xSql = xSql & " ,TBL_取扱商品.企業食材CD "
	xSql = xSql & " ,TBL_業者食材.業者食材CD "
	xSql = xSql & " ,TBL_業者食材.業者食材名称 "
'	xSql = xSql & " ,IsNull(TBL_設定.優先順位,9999) "
	xSql = xSql & " ,TBL_業者食材.規格 "
	xSql = xSql & " ,CASE WHEN TBL_設定.食材CD Is Null THEN 0 ELSE 1 END" 
	
	'***************  WK_食材情報 ﾃｰﾌﾞﾙ作成
	xSql = xSql & " FROM "
	xSql = xSql & " (SELECT 物流ｾﾝﾀｰ仕入先CD,企業CD,企業食材CD FROM M_物流ｾﾝﾀｰ取扱商品" 
	xSql = xSql & " WHERE 物流ｾﾝﾀｰ仕入先CD=" & aplngShiiresakiCd
	if clng(aplngCenterCd)<>0 then
		xSql = xSql & " AND 物流ｾﾝﾀｰCD = " & aplngCenterCd
	end if
	xSql = xSql & " GROUP BY 物流ｾﾝﾀｰ仕入先CD,企業CD,企業食材CD) TBL_取扱商品"
	xSql = xSql & " INNER JOIN (SELECT * FROM M_業者企業食材 WHERE 業者CD=" & aplngShiiresakiCd
	if agintShokuzaiNM<>"" then
		xSql = xSql & " AND 業者食材名称 Like '%" & agintShokuzaiNM & "%'"
	end if
	if agintShokuzaiCD_F<>"" then
		xSql = xSql & " AND	業者食材CD >='" & agintShokuzaiCD_F & "'"
	end if
	if agintShokuzaiCD_T<>"" then
		xSql = xSql & " AND 業者食材CD <='" & agintShokuzaiCD_T & "'"
	end if
	select case agintDispExpire
	case "0"
		xSql = xSql & " AND (取扱開始日 <='" & LEFT(agstrSysDate,10) & "' AND 取扱終了日 >='" & LEFT(agstrSysDate,10) & "')"
	case "2"
		xSql = xSql & " AND (取扱終了日 <'" & LEFT(agstrSysDate,10) & "')"
	case else
	end select
	if left(agstrTaisyoDate,1)<>"0" then
		xSql = xSql & " AND CASE WHEN IsNull(修正日付,'')='' THEN IsNull(登録日付,'') ELSE 修正日付 END >='" & agstrTaisyoDate & "'"
	end if
	xSql = xSql & ") TBL_業者食材"
	xSql = xSql & " ON TBL_取扱商品.物流ｾﾝﾀｰ仕入先CD=TBL_業者食材.業者CD"
	xSql = xSql & " AND TBL_取扱商品.企業食材CD=TBL_業者食材.企業食材CD"
	xSql = xSql & " AND TBL_取扱商品.企業CD=TBL_業者食材.企業CD"
	xSql = xSql & " INNER JOIN M_企業食材"
	xSql = xSql & " ON TBL_業者食材.食材ID=M_企業食材.旧食材ID"
	xSql = xSql & " AND TBL_取扱商品.企業CD=M_企業食材.企業CD"
	xSql = xSql & " AND TBL_取扱商品.企業食材CD=M_企業食材.企業食材CD"
	xSql = xSql & " LEFT JOIN "
	xSql = xSql & " (SELECT M_仕分ｸﾞﾙｰﾌﾟ設定_物流ｾﾝﾀｰ在庫.食材CD"
	xSql = xSql & " FROM M_仕分ｸﾞﾙｰﾌﾟ設定_物流ｾﾝﾀｰ在庫 "
	xSql = xSql & " WHERE M_仕分ｸﾞﾙｰﾌﾟ設定_物流ｾﾝﾀｰ在庫.物流ｾﾝﾀｰ仕入先CD=" & aplngShiiresakiCd 
	xSql = xSql & " AND M_仕分ｸﾞﾙｰﾌﾟ設定_物流ｾﾝﾀｰ在庫.物流ｾﾝﾀｰCD=" & aplngCenterCd 
	xSql = xSql & " AND M_仕分ｸﾞﾙｰﾌﾟ設定_物流ｾﾝﾀｰ在庫.仕分ｸﾞﾙｰﾌﾟCD=" & aplngGroupCd & ") TBL_設定 "
	xSql = xSql & " ON TBL_取扱商品.企業食材CD=TBL_設定.食材CD"
	
	

	xCnt=0
	objconn.execute xSql,xCnt
	
	if err<>0 then
		objConn.RollbackTrans
		call csOutputLogTxt(err.number, "afCreateWkData:" & err.Description, "Error","gmfi30")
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
'*  機能概要    : ワークテーブルよりよりデータ取得
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴　　: 2011/06/20 rev 11.6.20 新規作成 山村
'************************************************************************
Dim xSql

	'検索開始レコード位置設定 
	agintRcdCnt = 0
	
	xSql = "SELECT SESSIONID, 作成日時, 物流ｾﾝﾀｰ仕入先CD, 物流ｾﾝﾀｰCD, 仕分ｸﾞﾙｰﾌﾟCD, 業者食材CD, 食材名称, 規格, 選択" 
	xSql = xSql & " FROM WM_仕分ｸﾞﾙｰﾌﾟ設定_物流ｾﾝﾀｰ在庫 WITH (NOLOCK)"
	xSql = xSql & " WHERE SESSIONID ='" & agstrSessionID & "'"
	xSql = xSql & " AND 作成日時 = '" & agstrSysDate & "'"
	xSql = xSql & " AND 物流ｾﾝﾀｰCD = " & aplngCenterCd
	xSql = xSql & " AND 仕分ｸﾞﾙｰﾌﾟCD = " & aplngGroupCd
	select case agintPhase

	case "1","2"
		xSql = xSql & " AND 選択 = 1"
		xSql = xSql & " ORDER BY 業者食材CD"
	case "4","5"
	'未選択のみ表示・未選択
		xSql = xSql & " AND 選択 = 0"
		xSql = xSql & " ORDER BY 業者食材CD"
	case else
	'検索・全件
		xSql = xSql & " ORDER BY 業者食材CD"
	end select
	

	'検索データの取得
	'cfMkSearchTbl(SQL文、検索方向、表示件数、検索開始レコード位置、検索結果レコード数、結果格納配列、データベース接続解除）
	agintResultFlg = cfMkSearchTbl(xSql,agintKensakuHoko,agintHyojiKensu,agintRcdNum,agintRcdCnt,agvalTblData,false)
	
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
		call csOutputLogTxt(err.number,"afGetData(meisai.asp):ワークデータ取得[" & ERR.DESCRIPTION & "]SQL:" & agstrSQL, "Error","gmfi30")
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
'*  機能概要    : ワークテーブルを更新
'*  引数        : 無し
'*  戻り値      : True:成功、False:失敗
'*  備考        :
'*  更新履歴　　: 2011/06/20 rev 11.6.20 新規作成 山村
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
		
			xSql = "UPDATE WM_仕分ｸﾞﾙｰﾌﾟ設定_物流ｾﾝﾀｰ在庫 SET"
'			if Request("txtJuni" & xIdx)="0" or Request("txtJuni" & xIdx)="" then
'				xSql = xSql & " 優先順位=9999" 
'			else
'				xSql = xSql & " 優先順位=" & Request("txtJuni" & xIdx)
'			end if
			'選択区分
			if (Request("chkSentaku" & xIdx)="") then
				'未選択
				xSql = xSql & " 選択=0"
			else
				'選択
				xSql = xSql & " 選択=1"
			end if
			xSql = xSql & " WHERE SESSIONID = '" & agstrSessionID & "'"
			xSql = xSql &   " AND 作成日時 = '" & agstrSysDate & "'"
			xSql = xSql &   " AND 物流ｾﾝﾀｰ仕入先CD = " & aplngShiiresakiCd
			xSql = xSql &   " AND 物流ｾﾝﾀｰCD = " & aplngCenterCd
			xSql = xSql &   " AND 仕分ｸﾞﾙｰﾌﾟCD = " & aplngGroupCd
			xSql = xSql &   " AND 業者食材CD = '" & Request("hidShokuzaiCd" & xIdx) & "'"
		
			objconn.execute xSql
		
			if err<>0 then
				objConn.RollbackTrans
				call csOutputLogTxt(err.number,"afWkUpdate(meisai.asp):ワークテーブル更新[" & ERR.DESCRIPTION & "]SQL:" & xSql, "Error","gmfi30")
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

'ｴﾗｰ時も次のｽﾃｯﾌﾟへ進む
On Error Resume Next
	
	afUpdate=false

	objconn.BeginTrans
	
	xSql = "DELETE M_仕分ｸﾞﾙｰﾌﾟ設定_物流ｾﾝﾀｰ在庫" 
	xSql = xSql & " FROM M_仕分ｸﾞﾙｰﾌﾟ設定_物流ｾﾝﾀｰ在庫"
	xSql = xSql & " INNER JOIN"
	xSql = xSql &         " (SELECT * FROM WM_仕分ｸﾞﾙｰﾌﾟ設定_物流ｾﾝﾀｰ在庫 "
	xSql = xSql &          " WHERE SESSIONID = '" & agstrSessionID & "'"
	xSql = xSql &            " AND 作成日時 = '" & agstrSysDate & "'"
	xSql = xSql &            " AND 物流ｾﾝﾀｰ仕入先CD = " & aplngShiiresakiCd
	xSql = xSql &            " AND 物流ｾﾝﾀｰCD = " & aplngCenterCd
	xSql = xSql &            " AND 仕分ｸﾞﾙｰﾌﾟCD = " & aplngGroupCd & ") TMP_仕分ｸﾞﾙｰﾌﾟ設定"
	xSql = xSql &  " ON M_仕分ｸﾞﾙｰﾌﾟ設定_物流ｾﾝﾀｰ在庫.物流ｾﾝﾀｰ仕入先CD=TMP_仕分ｸﾞﾙｰﾌﾟ設定.物流ｾﾝﾀｰ仕入先CD" 
	xSql = xSql & " AND M_仕分ｸﾞﾙｰﾌﾟ設定_物流ｾﾝﾀｰ在庫.物流ｾﾝﾀｰCD=TMP_仕分ｸﾞﾙｰﾌﾟ設定.物流ｾﾝﾀｰCD"
	xSql = xSql & " AND M_仕分ｸﾞﾙｰﾌﾟ設定_物流ｾﾝﾀｰ在庫.仕分ｸﾞﾙｰﾌﾟCD=TMP_仕分ｸﾞﾙｰﾌﾟ設定.仕分ｸﾞﾙｰﾌﾟCD"
	xSql = xSql & " AND M_仕分ｸﾞﾙｰﾌﾟ設定_物流ｾﾝﾀｰ在庫.食材CD=TMP_仕分ｸﾞﾙｰﾌﾟ設定.食材CD"

	objconn.execute xSql,aglngRecCnt

	if err<>0 then
		objConn.RollbackTrans
		call csOutputLogTxt(err.number, "afUpdate(DELETE):" & err.Description, "Error","gmfi30")
		Call csInsLog(1,xSql,aglngRecCnt,ERR,ERR.DESCRIPTION,FALSE)
		call asMsgHTML("更新に失敗しました","")
		exit function
	end if
	
	Call csInsLog(1,xSql,aglngRecCnt,ERR,ERR.DESCRIPTION,FALSE)
	
	xSql = "INSERT INTO M_仕分ｸﾞﾙｰﾌﾟ設定_物流ｾﾝﾀｰ在庫 (" 
	xSql = xSql & " 物流ｾﾝﾀｰ仕入先CD" 
	xSql = xSql & ",物流ｾﾝﾀｰCD" 
	xSql = xSql & ",仕分ｸﾞﾙｰﾌﾟCD"
	xSql = xSql & ",食材CD" 
'	xSql = xSql & ",優先順位" 
	xSql = xSql & ",ﾕｰｻﾞID" 
	xSql = xSql & ",更新日付)"
	xSql = xSql & " SELECT" 
	xSql = xSql & " 物流ｾﾝﾀｰ仕入先CD"
	xSql = xSql & ",物流ｾﾝﾀｰCD"
	xSql = xSql & ",仕分ｸﾞﾙｰﾌﾟCD" 
	xSql = xSql & ",食材CD"
'	xSql = xSql & ",優先順位"
	xSql = xSql & ",'" & agstrUserId & "'"
	xSql = xSql & ",'" & agstrSysDate & "'"
	xSql = xSql & " FROM WM_仕分ｸﾞﾙｰﾌﾟ設定_物流ｾﾝﾀｰ在庫 "
	xSql = xSql & " WHERE SESSIONID = '" & agstrSessionID & "'"
	xSql = xSql &   " AND 作成日時 = '" & agstrSysDate & "'"
	xSql = xSql &   " AND 物流ｾﾝﾀｰ仕入先CD = " & aplngShiiresakiCd
	xSql = xSql &   " AND 物流ｾﾝﾀｰCD = " & aplngCenterCd
	xSql = xSql &   " AND 仕分ｸﾞﾙｰﾌﾟCD = " & aplngGroupCd 
	xSql = xSql &   " AND 選択=1"

	objconn.execute xSql,aglngRecCnt
	
	if err<>0 then
		objConn.RollbackTrans
		call csOutputLogTxt(err.number, "afUpdate(INSERT):" & err.Description, "Error","gmfi30")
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
	<% if (Request("hidUpFlg") = "3") and apstrMsg1= "" then %>
		<body onload="parent.fraKensaku.document.frmKensaku.submit();">
	<% else %>
		<body onload="CommandRedrawNone();parent.fraKensaku.document.frmKensaku.hidUpFlg.value=0;">
	<% end if%>
	
	<center>
	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
		<tr align="center">
			<td NOWRAP align="center">
			<center>
				<font color="red">
				<strong><%=apstrMsg1%><br><%=apstrMsg2%>
				</strong>
				</font>
			</center>
			</td>
		</tr>
	</table>
	</center>
	</body>
	</html>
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
