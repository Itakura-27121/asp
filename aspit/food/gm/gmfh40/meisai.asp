<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　  : meisai.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 明細画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2010/11/24 Ver 001 版数を001とする  by 神田
'************************************************************************
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp"-->

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<%=Master_StyleSheet%>">
<title>ロケーション設定マスタ</title>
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
	parent.fraCommand.location.href="command.asp?hidCommandPhase=1&hidSentakuEigyoCD=<%=request("selEigyosho")%>";
}
//検索実行後のコマンド画面の変更処理(検索データ無し)
function CommandRedrawNone()
{
	parent.fraCommand.location.href="command.asp";
}
-->
</script>

<%
'▼▼ 変数・定数宣言 ▼▼
'*** WM定数 ***
Const P_CON_WM_SESSIONID	= 0	'SESSIONID
Const P_CON_WM_CREATEDATE	= 1	'作成日時
Const P_CON_WM_SHIIRECD		= 2	'仕入先CD
Const P_CON_WM_EIGYOCD		= 3	'営業所CD
Const P_CON_WM_LOCATION		= 4	'棚番(ﾛｹｰｼｮﾝ)
Const P_CON_WM_SHOKUCD		= 5	'食材CD
Const P_CON_WM_SHOKUNM		= 6	'食材名称
Const P_CON_WM_KIKAKU		= 7	'規格
Const P_CON_WM_SETTEI		= 8	'設定
Const P_CON_WM_SENTAKU		= 9	'選択
'*** WK変数 ***
Dim apstrWkData()		'検索結果データ
Dim apintRcdNum			'レコードナンバー
Dim apintRcdCnt			'検索データ総数
Dim apintResultFlg      '検索結果フラグ
Dim apintHyojiKensu		'表示件数
Dim apintKensakuHoukou	'検索方向
Dim apstrCreateDate		'WK作成日時
Dim apstrSessionID		'WK作成SESSIONID
Dim aplngDataCnt		'表示しているﾃﾞｰﾀ件数
'*** 変更ﾃﾞｰﾀ ***
Dim apstrChgData()		'変更ﾃﾞｰﾀ
Dim aplngChgCnt			'変更ﾃﾞｰﾀ総数
'*** 共通変数 ***
Dim aplngShiireCd		'仕入先CD
Dim aplngEigyoCd        '営業所CD
Dim aplngLocation		'棚番(ﾛｹｰｼｮﾝ)
Dim aplngRecCnt			'登録件数用変数
Dim apintPhase			'フェイズ（0:検索 1:選択のみ表示 2:選択分 3:全件 4：未選択のみ表示 5：未選択)
'*** ﾒｯｾｰｼﾞ定数 ***
Const P_CON_UPD_SUCCESS	= "1"
Const P_CON_UPD_FALSE	= "2"
Const P_CON_GET_FALSE	= "3"
Const P_CON_DATA_NONE	= "4"
Const P_CON_DATA_DEL	= "5"
Const P_CON_ERROR		= "9"
'▲▲▲▲▲▲▲▲▲▲▲▲

	'メイン
	Call asMain

	'データベース接続解除
	Call cfCloseDatabase

Sub asMain()
'************************************************************************
'*  関数名    : Sub asMain()
'*  版数      : 001
'*  機能概要  : メイン処理
'*  引数      : 無し
'*  戻り値    : 無し
'*  備考      :
'*  更新履歴　: 2010/11/24 Ver 001 版数を001とする  by 神田
'************************************************************************
	
	'セッションチェック
	If Not cfSessionChk Then Exit Sub

	'DB接続
	Call cfConnectDatabase

	'変数ｾｯﾄ
	aplngShiireCd		= Clng(Session("wk_ComCD"))		'仕入先CD
	aplngEigyoCd		= Request("hidEigyoCd")			'引継営業所CD
	aplngLocation		= Request("hidLocation")		'引継ﾛｹｰｼｮﾝ
	apintHyojiKensu		= Request("selKensu")			'表示件数
	apintKensakuHoukou	= Request("hidKensakuHoukou")	'検索方向
	apintPhase			= Request("hidPhase")			'フェイズ(0:検索 1:選択のみ表示 2:選択分 3:全件 4：未選択のみ 5：未選択)
	apintRcdNum			= cint(Request("hidRcdNumber"))
	apstrSessionID		= Request("hidSessionID")		'セッションID
	apstrCreateDate		= Request("hidSysDate")			'作成日付
	aplngChgCnt			= -1							'変更ﾃﾞｰﾀ総数初期値ｾｯﾄ
	
	'初期表示時、ﾏｽﾀﾃﾞｰﾀをWKに登録
	If Request("hidFirstFlg") = "0" Then
		If Not (afCreateWkData()) Then 	Exit Sub
	End If
	
	Select Case Request("hidUpFlg")
		'◆初期表示・前へ、次へボタンで更新なし
		Case "0"
			'明細ﾃﾞｰﾀ取得
			If Not afGetWkData() Then Exit Sub
			'明細表示
			Call asEditHTML()
	
		'◆前へ・次へボタンで更新あり	
		Case "1"
			'WKデータ更新
			If Not (afWkUpdate()) Then Exit Sub
			'明細ﾃﾞｰﾀ取得
			If Not afGetWkData() Then Exit Sub
			'明細表示
			Call asEditHTML()
			
		'◆更新ボタン
		Case "2"
			'WKデータ更新
			If Not (afWkUpdate()) Then Exit Sub
			'マスタにデータ更新
			If Not (afMstUpdate()) Then Exit Sub
			'更新終了のHTML表示
			Call asMsgHTML(P_CON_UPD_SUCCESS)

		'◆更新後、検索実行
		Case "3"
			'WKデータ更新
			If Not (afWkUpdate()) Then Exit Sub
			'マスタにデータ更新
			If Not (afMstUpdate()) Then Exit Sub
			'検索実行
			Call asMsgHTML("")
	End Select

	
End Sub

Function afCreateWkData()
'************************************************************************
'*  関数名    : Function afCreateWkData()
'*  版数      : 001
'*  機能概要  : ﾏｽﾀﾃﾞｰﾀ取得→WKの作成
'*  引数      : 無し
'*  戻り値    : True:成功 / False:失敗
'*  備考      :
'*  更新履歴　: 2010/11/24 Ver 001 版数を001とする  by 神田
'************************************************************************
Dim xSql
Dim xCnt
Dim xKoushinbi

On Error Resume Next

	afCreateWkData = False
	
	'■■ SessionIDと作成日時のｾｯﾄ ■■
	apstrSessionID  = Session.SessionID
	apstrCreateDate = cfSetDatetime()
	
	'■■ SQL文 ■■
	xSql = ""
	xSql = xSql & " INSERT INTO WM_ﾛｹｰｼｮﾝ設定 "
	xSql = xSql & " SELECT DISTINCT "
	xSql = xSql &   apstrSessionID & " AS SESSIONID"
	xSql = xSql & ",'" & apstrCreateDate & "' AS 作成日時"
	xSql = xSql & ","  & aplngShiireCd & " AS 仕入先CD"
	xSql = xSql & ","  & aplngEigyoCd & " AS 営業所CD"
	xSql = xSql & ",CASE WHEN M_ﾛｹｰｼｮﾝ設定.営業所CD = " & Request("selEigyosho") & " AND M_ﾛｹｰｼｮﾝ設定.棚番 <> " & Request("selLocation") & " THEN M_ﾛｹｰｼｮﾝ設定.棚番"
	xSql = xSql &			" ELSE " & aplngLocation & " END AS 棚番"
	xSql = xSql & ",TBL_業者企業食材.業者食材CD"
	xSql = xSql & ",TBL_業者企業食材.業者食材名称"
	xSql = xSql & ",TBL_業者企業食材.規格"
	xSql = xSql & ",CASE WHEN M_ﾛｹｰｼｮﾝ設定.営業所CD = " & Request("selEigyosho") & " AND M_ﾛｹｰｼｮﾝ設定.棚番 <> " & Request("selLocation") & " THEN 1 ELSE 0 END AS 設定"
	xSql = xSql & ",CASE WHEN M_ﾛｹｰｼｮﾝ設定.営業所CD = " & Request("selEigyosho") & " AND M_ﾛｹｰｼｮﾝ設定.棚番 = " & Request("selLocation") & " THEN 1 ELSE 0 END AS 選択"
	xSql = xSql & " FROM "
	xSql = xSql &		 " (SELECT 業者CD"
	xSql = xSql & 				" ,業者食材CD"
	xSql = xSql & 				" ,MAX(業者食材名称) AS 業者食材名称"
	xSql = xSql & 				" ,MAX(規格) AS 規格"
	xSql = xSql & 				" ,MAX(取扱終了日) AS 取扱終了日"
	xSql = xSql & 				" ,MAX(修正日付) AS 修正日付"
	xSql = xSql & 				" ,MAX(登録日付) AS 登録日付"
	xSql = xSql &		"  FROM M_業者企業食材"
	xSql = xSql &		"  WHERE M_業者企業食材.業者CD = " & Clng(Session("wk_ComCD"))
	xSql = xSql &		"  GROUP BY 業者CD,業者食材CD"
	xSql = xSql &		"  ) AS TBL_業者企業食材"
	xSql = xSql & " LEFT JOIN M_ﾛｹｰｼｮﾝ設定"
	xSql = xSql & " ON  M_ﾛｹｰｼｮﾝ設定.仕入先CD = TBL_業者企業食材.業者CD"
	xSql = xSql & " AND M_ﾛｹｰｼｮﾝ設定.業者食材CD = TBL_業者企業食材.業者食材CD"
	xSql = xSql & " AND M_ﾛｹｰｼｮﾝ設定.営業所CD = " & aplngEigyoCd
	'***** 条件 *****
	xSql = xSql & " WHERE TBL_業者企業食材.業者CD = " & Clng(Session("wk_ComCD"))
	'最終更新日
	If Cint(Request("selDateYear")) <> 0 Then
		xKoushinbi	= Right("0000" & Request("selDateYear"),4) & "/" & Right("00" & Request("selDateMonth"),2) & "/" & Right("00" & Request("selDateDay"),2)'最終更新日
		xSql = xSql & " AND CASE WHEN TBL_業者企業食材.修正日付 <> '' THEN TBL_業者企業食材.修正日付"
		xSql = xSql &                                             " ELSE TBL_業者企業食材.登録日付 END >= '" & xKoushinbi & "'"
	End If
	'取扱食材
	If Request("rdoToriatukai") = "0" Then	'取扱中
		xSql = xSql & " AND TBL_業者企業食材.取扱終了日 >= '" & Format(now,"yyyy/mm/dd") & "'"
	ElseIf Request("rdoToriatukai") = "2" Then	'取扱終了
		xSql = xSql & " AND TBL_業者企業食材.取扱終了日 < '" & Format(now,"yyyy/mm/dd") & "'"
	End If
	'食材CD_From
	If Request("txtShokuCdFrom") <> "" Then
		xSql = xSql & " AND TBL_業者企業食材.業者食材CD >= '" & Request("txtShokuCdFrom") & "'"
	End If
	'食材CD_To
	If Request("txtShokuCdTo") <> "" Then
		xSql = xSql & " AND TBL_業者企業食材.業者食材CD <= '" & Request("txtShokuCdTo") & "'"
	End If
	'食材名
	If Request("txtShokuNm") <> "" Then
		xSql = xSql & "AND TBL_業者企業食材.業者食材名称 LIKE '%" & Request("txtShokuNm") & "%'" 
	End If
	'***** 表示順 *****
	xSql = xSql & " ORDER BY 業者食材CD,業者食材名称"

	xCnt=0
	objconn.execute xSql,xCnt
	If err<>0 Then
		Call csOutputLogTxt(err.number, "afCreateWkData:" & err.Description, "Error","gmfh40")
		Call asMsgHTML(P_CON_GET_FALSE)
		Exit Function
	End If
	
	If xCnt=0 Then
		Call asMsgHTML(P_CON_DATA_NONE)
		Exit Function
	End If
	
	afCreateWkData=true
	
End Function

Function afGetWkData()
'************************************************************************
'*  関数名    : Function afGetWkData()
'*  版数      : 001
'*  機能概要  : WKから明細表示用ﾃﾞｰﾀ取得
'*  引数      : 無し
'*  戻り値    : True:取得成功 / False:取得失敗
'*  備考      :
'*  更新履歴　: 2010/11/24 Ver 001 版数を001とする  by 神田
'************************************************************************
Dim xSql
	
	afGetWkData = False
	
	'検索開始レコード位置設定 
	apintRcdCnt = 0
	
	xSql = ""
	xSql = xSql & " SELECT * "
	xSql = xSql & " FROM WM_ﾛｹｰｼｮﾝ設定 WITH (NOLOCK)"
	xSql = xSql & " WHERE SESSIONID = '" & apstrSessionID & "'"
	xSql = xSql & " AND   作成日時 = '" & apstrCreateDate & "'"

	Select Case apintPhase

		Case "1"
			xSql = xSql & " AND 選択 = 1"
			xSql = xSql & " ORDER BY 食材CD"
		Case "2"
		'選択分
			xSql = xSql & " AND 選択 = 1"
			xSql = xSql & " ORDER BY 食材CD"
		Case "4"
		'未選択のみ表示・未選択
			xSql = xSql & " AND 選択 = 0"
			xSql = xSql & " ORDER BY 食材CD"
		Case "5"
		'未選択のみ表示・未選択
			xSql = xSql & " AND 選択 = 0" 
			xSql = xSql & " ORDER BY 食材CD"
		Case Else
		'検索・全件
			xSql = xSql & " ORDER BY 食材CD"
	End Select
	
	'検索データの取得
	'cfMkSearchTbl(SQL文、検索方向、表示件数、検索開始レコード位置、検索結果レコード数、結果格納配列、データベース接続解除）
	apintResultFlg = cfMkSearchTbl(xSql,apintKensakuHoukou,apintHyojiKensu,apintRcdNum,apintRcdCnt,apstrWkData,false)
	
	Select Case apintResultFlg
		Case SQL_NG
		'ｴﾗｰ処理
			Call csOutputLogTxt(err.number, "afGetWkData:" & err.Description, "Error","gmfh40")
			Call asMsgHTML(P_CON_ERROR)
			Exit Function
			
		Case SQL_DATA_NONE
		'ﾃﾞｰﾀ無し処理
			If Request("hidmeisaiFlg") <> 1  Then
				Call asMsgHTML(P_CON_DATA_NONE)
				Exit Function
			End If
			'表示用ﾃﾞｰﾀ数ｾｯﾄ
			aplngDataCnt = -1
	
		Case SQL_DATA_DEL
		'他ﾕｰｻﾞからのﾃﾞｰﾀ削除時の処理
			Call asMsgHTML(P_CON_DATA_DEL)
			Exit Function
			
		Case Else
		'ﾃﾞｰﾀ有り
			'表示用ﾃﾞｰﾀ数ｾｯﾄ
			aplngDataCnt = Ubound(apstrWkData,2)
	End Select
	
	afGetWkData = True

End Function


Sub asEditHTML()
'************************************************************************
'*  関数名    : Sub asEditHTML()
'*  版数      : 001
'*  機能概要  : 明細表示HTML文作成
'*  引数      : 無し
'*  戻り値    : 無し
'*  備考      :
'*  更新履歴　: 2010/11/24 Ver 001 版数を001とする  by 神田
'************************************************************************
Dim xPage			'現在ページ
Dim xPageMax		'総ページ数
Dim xVisibleBtnPrev	'前のデータ可視スタイル
Dim xVisibleBtnNext	'前のデータ可視スタイル
Dim xIdx			'一時INDEX
Dim xChecked		'ﾁｪｯｸﾎﾞｯｸｽChecked変数
Dim xSettei			'設定名

	'**現在ページ**
	xPage = apintRcdNum/CInt(apintHyojiKensu)+1
	'**総ページ数**
	xPageMax = (apintRcdCnt + CInt(apintHyojiKensu) - 1) \ CInt(apintHyojiKensu)
	'**ﾎﾞﾀﾝvisible制御**
	If apintResultFlg=BUTTON_NEXT Or apintResultFlg=BUTTON_NONE Then
		xVisibleBtnPrev = "hidden"
	Else
		xVisibleBtnPrev = "visible"
	End If
	If apintResultFlg=BUTTON_BACK Or apintResultFlg=BUTTON_NONE Then
		xVisibleBtnNext = "hidden"
	Else
		xVisibleBtnNext = "visible"
	End If
%>

<script language="JavaScript">
<!--


//指定ページへ
function MovePage(xNum)
{
	frmMeisai.hidKensakuHoukou.value=1;
	frmMeisai.hidPhase.value=<%=apintPhase%>;
	frmMeisai.hidRcdNumber.value=<%=apintHyojiKensu%> * (xNum - 2);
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
	frmMeisai.hidPhase.value=6;
	frmMeisai.hidKensakuHoukou.value=0;
	frmMeisai.hidRcdNumber.value=0;
	frmMeisai.submit();
}
//変更有無設定用
function setChanged() {
	frmMeisai.hidUpFlg.value=1;
	parent.fraKensaku.document.frmKensaku.hidUpFlg.value=1;
}

//ﾁｪｯｸﾎﾞｯｸｽ全選択・全選択解除処理
//jCnt:表示件数 , jMode:ﾁｪｯｸﾓｰﾄﾞ/0→ﾁｪｯｸはずす/1→ﾁｪｯｸつける
function asChangeChk(jCnt,jMode){
var jIdx
var jChkName
	for(jIdx=0; jIdx<jCnt+1; jIdx++){
	jChkName = eval('document.frmMeisai.chkSentaku' + jIdx)	//checkbox名設定
		if (jMode==1){
			//全てﾁｪｯｸをつける
			jChkName.checked = true;
		}else{
			//全てﾁｪｯｸをはずす
			jChkName.checked = false;
		}
	}
	setChanged();
}

-->
</script>

<body onload="CommandRedrawOK();">
	<center>
	<form action="meisai.asp" method="post" name="frmMeisai" target="fraMeisai" onsubmit="return false">
	<!--ボタン・件数部-->
	<table width="740px" align="center" border="0" cellspacing="0" cellpadding="0">
	<tr>
		<td width="24%" align="right">
			<table cellspacing="0" cellpadding="1">
			<tr>
				<td>
					<!-- 全選択 -->
					<input type="button" name="btnAllChk" value="全選択" style="width: 75px" onclick="asChangeChk(<%=aplngDataCnt%>,1);">
				</td>
				<td>
					<!-- 全選択解除 -->
					<input type="button" name="btnNonChk" value="全選択解除" style="width: 75px" onclick="asChangeChk(<%=aplngDataCnt%>,0);">
				</td>
			</tr>
			</table>
		</td>
		<td width="52%" align="center">
			<table width="100%" border="0" cellspacing="0" cellpadding="1">
			<tr>
				<td width="20%" align="right">
					<input type="button" value="前のデータ" name="btnBefore"
					 onclick="moveBefore();" style="width: 75px; visibility:<%=xVisibleBtnPrev%>">
				</td>
				<td width="60%" align="center">
					<table width="100%" border="1" cellspacing="0" cellpadding="1" bordercolor="<%=MASTER_TABLE_BORDERCOLOR%>"
					 bordercolordark="<%=MASTER_TABLE_BORDERCOLORDARK%>" bordercolorlight="<%=MASTER_TABLE_BORDERCOLORLIGHT%>">
					<tr>
						<td nowrap align="center" bgcolor="<%=MASTER_TABLE_TITLE%>">
							<font color="white">
								件数：<strong><% =apintRcdCnt %></strong>件（
								<select size="1" name="selPage" onchange="MovePage(this.value);" style="width:45px">
							<%For xIdx = 1 To xPageMax
								If xIdx = xPage Then%>
									<option value="<%=xIdx%>" selected><%=xIdx%></option>
								<%Else%>
									<option value="<%=xIdx%>"><%=xIdx%></option>
								<%End If
							Next%>
								</select>
								 / <%=xPageMax%>ページ）
							</font>
						</td>
					</tr>
					</table>
				</td>
				<td width="20%" align="left">
					<input type="button" value="次のデータ" name="btnAfter"
					 onclick="moveAfter();" style="width: 75px; visibility:<% =xVisibleBtnNext %>">
				</td>
			</tr>
			</table>
		</td>
		<td width="24%" align="left">
			<table cellspacing="0" cellpadding="1">
			<tr>
				<td>
					<!-- 選択分／未選択 -->
					<input type="button" name="btnSentaku" value="<%=Request("hidBtnMode")%>" style="width:75px"
					 onclick="changeSelect();">
				</td>
				<td>
					<!-- 全件 -->
					<input type="button" name="btnSentaku" value="全件" style="width: 75px" onclick="changeAll();">
				</td>
				<td>
					<input type="reset" value="入力リセット" name="btnreset" style="width:75px">
				</td>
			</tr>
			</table>
		</td>
	</tr>
	</table>
	
	<!--見出し・明細部-->
	<table width="800px" align="center" border="1" cellspacing="1" cellpadding="0" bordercolor="<%=MASTER_TABLE_BORDERCOLOR%>"
	 bordercolordark="<%=MASTER_TABLE_BORDERCOLORDARK%>" bordercolorlight="<%=MASTER_TABLE_BORDERCOLORLIGHT%>">
	<tr height="20px" bgcolor="<%=MASTER_TABLE_TITLE%>">
		<td width="15%" align="center"><font color="white">食材コード</font></td>
		<td width="45%" align="center"><font color="white">食材名</font></td>
		<td width="25%" align="center"><font color="white">規格</font></td>
		<td width="7%"  align="center"><font color="white">選択</font></td>
		<td width="8%"  align="center"><font color="white">他設定</font></td>
	</tr>
<%'取得レコード分のHTML出力
	For xIdx = 0 To aplngDataCnt%>
	<tr height="23px" bgcolor="<%=MASTER_TABLE_FIELD%>">
		<!--食材CD-->
		<td align="right">
			<%=apstrWkData(P_CON_WM_SHOKUCD,xIdx)%>
			<input type="hidden" name="hidShokuzaiCd<%=xIdx%>" value="<%=apstrWkData(P_CON_WM_SHOKUCD,xIdx)%>">
		</td>
		<!--食材名-->
		<td align="left">
			<%=cfSetSpace(apstrWkData(P_CON_WM_SHOKUNM,xIdx))%>
		</td>
		<!--規格-->
		<td align="left">
			<%=cfSetSpace(apstrWkData(P_CON_WM_KIKAKU,xIdx))%>
		</td>
		<!--選択-->
		<%'checked制御
		If Cstr(apstrWkData(P_CON_WM_SENTAKU,xIdx)) = "1" Then
			xChecked = "checked"
		Else
			xChecked = ""
		End If%>
		<td align="center">
			<input type="checkbox" name="chkSentaku<%=xIdx%>" value="1" onclick="setChanged();" <%=xChecked%>>
		</td>
		<!--他設定-->
		<%'設定名
		If Cstr(apstrWkData(P_CON_WM_SETTEI,xIdx)) = "1" Then
			xSettei = "有"
		Else
			xSettei = "&nbsp;"
		End If%>
		<td align="center">
			<%=xSettei%>
		</td>
	</tr>
<%Next%>
	</table>
	<input type="hidden" name="hidSessionID"value="<%=apstrSessionID%>">	<%'ｾｯｼｮﾝID%>
	<input type="hidden" name="hidSysDate"	value="<%=apstrCreateDate%>">	<%'作成日付%>
	<input type="hidden" name="hidEigyoCd"	value="<%=aplngEigyoCd%>">		<%'営業所CD%>
	<input type="hidden" name="hidLocation"	value="<%=aplngLocation%>">		<%'棚番(ﾛｹｰｼｮﾝ)%>
	<input type="hidden" name="selKensu"	value="<%=apintHyojiKensu%>">	<%'表示件数%>
	<input type="hidden" name="hidPhase"	value="<%=apintPhase%>">		<%'ﾌｪｲｽﾞ%>
	<input type="hidden" name="hidRcdNumber"value="<%=apintRcdNum%>">		<%'開始ﾚｺｰﾄﾞ位置%>
	<input type="hidden" name="hidMeisaiCnt"value="<%=aplngDataCnt%>">		<%'明細件数%>
	<input type="hidden" name="hidmeisaiFlg" value=0>						<%'ﾌｪｲｽﾞ%>
	<input type="hidden" name="hidKensakuHoukou">							<%'検索方向%>
	<input type="hidden" name="hidUpFlg"	 value=0>						<%'更新ﾌﾗｸﾞ%>
	<input type="hidden" name="hidBtnMode"	 value="<%=Request("hidBtnMode")%>">	<%'ﾎﾞﾀﾝﾓｰﾄﾞ%>	
	</form>
	</center>
</body>
</html>
<%
End Sub


Function afWkUpdate()
'************************************************************************
'*  関数名    : Function afWkUpdate()
'*  版数      : 001
'*  機能概要  : ﾜｰｸ更新処理
'*  引数      : 無し
'*  戻り値    : True:成功 / False:失敗
'*  備考      :
'*  更新履歴　: 2010/11/24 Ver 001 版数を001とする  by 神田
'************************************************************************
Dim xSql	
Dim xIdx
 
On Error Resume Next
	
	afWkUpdate = False
	
	'明細表示件数が1件も無いときは処理終了
	If Cint(Request("hidMeisaiCnt")) < 0 then
		afWkUpdate = True
		Exit Function
	End If 
	
	'*** 更新処理 ***
	For xIdx=0 To Cint(Request("hidMeisaiCnt"))		
		xSql = "UPDATE WM_ﾛｹｰｼｮﾝ設定 SET"
		'選択区分
		If Request("chkSentaku" & xIdx) = "" Then
			'未選択
			xSql = xSql & " 選択 = 0"
		Else
			'選択
			xSql = xSql & " 選択 = 1"
		End If
		xSql = xSql & " WHERE SESSIONID = '" & apstrSessionID & "'"
		xSql = xSql &   " AND 作成日時 = '" & apstrCreateDate & "'"
		xSql = xSql &   " AND 仕入先CD = " & aplngShiireCd
		xSql = xSql &   " AND 営業所CD = " & aplngEigyoCd
		xSql = xSql &   " AND 食材CD = '" & Request("hidShokuzaiCd" & xIdx) & "'"
		
		objconn.execute xSql
		If err<>0 Then
			Call csOutputLogTxt(err.number, "afWkUpdate:" & err.Description, "Error","gmfh40")
			Call asMsgHTML(P_CON_ERROR)
			Exit Function
		End If
	Next
	
	afWkUpdate = True
	
End Function


Function afMstUpdate()
'************************************************************************
'*  関数名    : Function afMstUpdate()
'*  版数      : 001
'*  機能概要  : 更新処理
'*  引数      : 無し
'*  戻り値    : True:成功 / False:失敗
'*  備考      :
'*  更新履歴　: 2010/11/24 Ver 001 版数を001とする  by 神田
'************************************************************************
Dim xSql
Dim xCnt

On Error Resume Next
	
	afMstUpdate = False
	
	objconn.BeginTrans
	
	'■■ WK棚番をUpdate ～選択ﾌﾗｸﾞがついているものは棚番を引継ﾛｹｰｼｮﾝにｾｯﾄ～■■
	'***** SQL文 *****
	xSql = ""
	xSql = xSql & " UPDATE WM_ﾛｹｰｼｮﾝ設定 SET"
	xSql = xSql & " 棚番 = " & aplngLocation	'棚番ｾｯﾄ
	xSql = xSql & " WHERE SESSIONID = '" & apstrSessionID & "'"
	xSql = xSql & " AND   作成日時 = '" & apstrCreateDate & "'"
	xSql = xSql & " AND   仕入先CD = " & aplngShiireCd
	xSql = xSql & " AND   営業所CD = " & aplngEigyoCd
	xSql = xSql & " AND   選択 = 1"
	'***** SQL実行 *****
	objconn.execute xSql,aplngRecCnt
	If err<>0 Then
		objConn.RollbackTrans
		Call csOutputLogTxt(err.number, "afMstUpdate:" & err.Description, "Error","gmfh40")
		Call asMsgHTML(P_CON_UPD_FALSE)
		Exit Function
	End If


	'■■ 変更した食材をﾁｪｯｸ ■■
	'***** SQL文 *****
	xSql = ""
	xSql = xSql & " SELECT WM_ﾛｹｰｼｮﾝ設定.食材CD,WM_ﾛｹｰｼｮﾝ設定.食材名称"
	xSql = xSql & " FROM WM_ﾛｹｰｼｮﾝ設定"
	xSql = xSql & " INNER JOIN M_ﾛｹｰｼｮﾝ設定"
	xSql = xSql & " ON  M_ﾛｹｰｼｮﾝ設定.仕入先CD = WM_ﾛｹｰｼｮﾝ設定.仕入先CD"
	xSql = xSql & " AND M_ﾛｹｰｼｮﾝ設定.営業所CD = WM_ﾛｹｰｼｮﾝ設定.営業所CD"
	xSql = xSql & " AND M_ﾛｹｰｼｮﾝ設定.業者食材CD = WM_ﾛｹｰｼｮﾝ設定.食材CD"
	xSql = xSql & " AND M_ﾛｹｰｼｮﾝ設定.棚番 <> WM_ﾛｹｰｼｮﾝ設定.棚番"
	xSql = xSql & " WHERE WM_ﾛｹｰｼｮﾝ設定.SESSIONID = '" & apstrSessionID & "'"
	xSql = xSql & " AND   WM_ﾛｹｰｼｮﾝ設定.作成日時 = '" & apstrCreateDate & "'"
	'***** 検索データの取得 *****
	Select Case cfMkArraySearchData(xSql,xCnt,apstrChgData,False)
		Case SQL_NG
		'ｴﾗｰ時
			objConn.RollbackTrans
			Call csOutputLogTxt(err.number, "afMstUpdate:" & err.Description, "Error","gmfh40")
			Call asMsgHTML(P_CON_UPD_FALSE)
			Exit Function
		Case SQL_SUCCESS
		'ﾃﾞｰﾀ有り
			aplngChgCnt = Ubound(apstrChgData,2)
	End Select


	'■■ ﾏｽﾀを削除 ■■
	'***** SQL文 *****
	xSql = ""
	xSql = xSql & " DELETE FROM M_ﾛｹｰｼｮﾝ設定"
	xSql = xSql & " FROM M_ﾛｹｰｼｮﾝ設定"
	xSql = xSql & " INNER JOIN WM_ﾛｹｰｼｮﾝ設定"
	xSql = xSql & " ON  M_ﾛｹｰｼｮﾝ設定.仕入先CD = WM_ﾛｹｰｼｮﾝ設定.仕入先CD"
	xSql = xSql & " AND M_ﾛｹｰｼｮﾝ設定.営業所CD = WM_ﾛｹｰｼｮﾝ設定.営業所CD"
	xSql = xSql & " AND M_ﾛｹｰｼｮﾝ設定.業者食材CD = WM_ﾛｹｰｼｮﾝ設定.食材CD"
	xSql = xSql & " AND NOT(WM_ﾛｹｰｼｮﾝ設定.設定 = 1 AND WM_ﾛｹｰｼｮﾝ設定.選択 = 0)"
	xSql = xSql & " AND WM_ﾛｹｰｼｮﾝ設定.SESSIONID = '" & apstrSessionID & "'"
	xSql = xSql & " AND WM_ﾛｹｰｼｮﾝ設定.作成日時 = '" & apstrCreateDate & "'"
	xSql = xSql & " WHERE M_ﾛｹｰｼｮﾝ設定.仕入先CD = " & aplngShiireCd
	xSql = xSql & " AND M_ﾛｹｰｼｮﾝ設定.営業所CD = " & aplngEigyoCd
	'***** SQL実行 *****
	objconn.execute xSql,aplngRecCnt
	If err<>0 Then
		objConn.RollbackTrans
		Call csOutputLogTxt(err.number, "afMstUpdate:" & err.Description, "Error","gmfh40")
		Call asMsgHTML(P_CON_UPD_FALSE)
		Exit Function
	End If	
	Call csInsLog(1,xSql,aplngRecCnt,ERR,ERR.DESCRIPTION,FALSE)


	'■■ ﾏｽﾀに登録 ■■
	'***** SQL文 *****
	xSql = ""
	xSql = xSql & " INSERT INTO M_ﾛｹｰｼｮﾝ設定"
	xSql = xSql & " SELECT 仕入先CD"
	xSql = xSql &		" ,営業所CD"
	xSql = xSql &		" ,棚番"
	xSql = xSql &		" ,食材CD"
	xSql = xSql &		" ,'" & Session("LogonID") & "'"
	xSql = xSql &		" ,'" & cfSetdatetime() & "'"
	xSql = xSql & " FROM WM_ﾛｹｰｼｮﾝ設定"
	xSql = xSql & " WHERE WM_ﾛｹｰｼｮﾝ設定.SESSIONID = '" & apstrSessionID & "'"
	xSql = xSql & " AND   WM_ﾛｹｰｼｮﾝ設定.作成日時 = '" & apstrCreateDate & "'"
	xSql = xSql & " AND   仕入先CD = " & aplngShiireCd
	xSql = xSql & " AND   営業所CD = " & aplngEigyoCd
	xSql = xSql & " AND   選択 = 1"
	'***** SQL実行 *****
	objconn.execute xSql,aplngRecCnt
	If err<>0 Then
		objConn.RollbackTrans
		Call csOutputLogTxt(err.number, "afMstUpdate:" & err.Description, "Error","gmfh40")
		Call asMsgHTML(P_CON_UPD_FALSE)
		Exit Function
	End If
	Call csInsLog(1,xSql,aplngRecCnt,ERR,ERR.DESCRIPTION,FALSE)
		
	objConn.CommitTrans

	afMstUpdate=true
	
End Function
%>

<%
Sub asMsgHTML(xMsgCd)
'************************************************************************
'*  関数名    : Sub asMsgHTML()
'*  版数      : 001
'*  機能概要  : メッセージHTML文作成
'*  引数      : xMsgCd:ﾒｯｾｰｼﾞｺｰﾄﾞ
'*  戻り値    : 無し
'*  備考      :
'*  更新履歴　: 2010/11/24 Ver 001 版数を001とする  by 神田
'************************************************************************
Dim xIdx
Dim xMsg

	Select Case xMsgCd
		Case P_CON_UPD_SUCCESS
			If aplngChgCnt >= 0 Then
				'変更食材有りの場合
				xMsg = "登録が完了しました(以下の食材のロケーションが変更されました)"
			Else
				'変更食材無しの場合
				xMsg = "登録が完了しました"
			End If
			
		Case P_CON_UPD_FALSE
			xMsg = "更新に失敗しました"
			
		Case P_CON_GET_FALSE
			xMsg = "データ取得に失敗しました"
			
		Case P_CON_DATA_NONE
			xMsg = "検索データはありませんでした"
		
		Case P_CON_DATA_DEL
			xMsg = "ユーザによりデータが削除されています<br>検索をやり直してください"
			
		Case P_CON_ERROR
			xMsg = "データベースエラー(管理者に問い合わせてください)"
		
		Case Else
			xMsg = ""
	End Select
%>
	
<%If (Request("hidUpFlg") = "3") Then%>
	<body onload="parent.fraKensaku.document.frmKensaku.submit();">
<%Else%>
	<body onload="CommandRedrawNone();parent.fraKensaku.document.frmKensaku.hidUpFlg.value=0;">
<%End If%>
	
<center>
<table border="0" cellspacing="0" cellpadding="0" align="center" height="100%" width="100%">
<tr><td>
	<table border="0" cellspacing="0" cellpadding="0" align="center">
	<tr align="center">
		<td nowrap align="center">
			<font color="red" >
			<strong><%=xMsg%></strong>
			</font>
		</td>
	</tr>
	</table>
<%If aplngChgCnt >= 0 Then	'変更食材有りの場合%>
	<p>
	<table border="0" cellspacing="0" cellpadding="0" align="center">
	<%For xIdx = 0 To aplngChgCnt	'登録完了ﾒｯｾｰｼﾞ%>
		<tr align="center">
			<td nowrap width="20%"></td>
			<td nowrap align="left" width="25%">
				<font color="red" >
				<strong>食材CD：<%=apstrChgData(0,xIdx)%></strong>
				</font>
			</td>
			<td nowrap width="5%"></td>
			<td nowrap align="left" width="50%">
				<font color="red" >
				<strong>食材名称：<%=apstrChgData(1,xIdx)%></strong>
				</font>
			</td>
		</tr>
	<%Next%>
	</table>
<%End If%>
	</td></tr>
</table>
</center>
</body>
</html>

<%
End Sub
%>
