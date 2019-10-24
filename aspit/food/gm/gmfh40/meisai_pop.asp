<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　  : meisai_pop.asp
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
<!--#INCLUDE FILE="../../../food/common/putlog.asp"-->

<html>
<head><meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft FrontPage 4.0">
<link rel="StyleSheet" type="text/css" href="<%=Master_StyleSheet%>">
</head>
<%
'▼▼ 変数 ▼▼
'** HTML表示用ﾃﾞｰﾀ **
Dim apstrBeforeData()	'複写元ﾃﾞｰﾀ
Dim apstrAfterData()	'複写先ﾃﾞｰﾀ
'** 登録用ﾃﾞｰﾀ **
Dim apstrInsBfrData()	'複写元ﾃﾞｰﾀ(業者食材CDのみ)
Dim apstrDsplyData()	'登録変更ﾃﾞｰﾀ
Dim aplngDsplyCnt		'登録変更ﾃﾞｰﾀ総数
'▲▲▲▲▲▲▲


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

	'初期値
	aplngDsplyCnt = -1

	Select Case Cstr(Request("hidPhase"))
		Case "0"
		'初期画面表示
			'ﾃﾞｰﾀ取得
			If Not afGetData() Then Exit Sub
			'HTML表示
			Call asEditHTML()

		Case "1"
		'登録処理
			If Not afUpdateData() Then Exit Sub
			'登録完了ﾒｯｾｰｼﾞ表示
			Call asErrorHTML(99)
	End Select


End Sub


Function afGetData()
'************************************************************************
'*  関数名    : Function afGetData()
'*  版数      : 001
'*  機能概要  : ﾃﾞｰﾀ取得
'*  引数      : 無し
'*  戻り値    : True:取得成功 / False:取得失敗
'*  備考      :
'*  更新履歴　: 2010/11/24 Ver 001 版数を001とする  by 神田
'************************************************************************
Dim xCmnSql
Dim xSql
Dim xCnt
	
	afGetData = False
	
	'***** 複写元ﾃﾞｰﾀ取得 *****
	xSql = ""
	xSql = xSql & " SELECT"
	xSql = xSql & " CASE WHEN M_仕入先営業所.営業所名称 IS NULL THEN '設定なし' ElSE M_仕入先営業所.営業所名称 END AS 営業所名称"
	xSql = xSql & ",M_ﾛｹｰｼｮﾝ.ﾛｹｰｼｮﾝ名称"
	xSql = xSql & ",CASE WHEN TBL_ﾛｹｰｼｮﾝ設定.件数 IS NULL THEN 0 ELSE TBL_ﾛｹｰｼｮﾝ設定.件数 END AS 件数"
	xSql = xSql & ",M_ﾛｹｰｼｮﾝ.営業所CD"
	xSql = xSql & " FROM M_ﾛｹｰｼｮﾝ"
	xSql = xSql & " LEFT JOIN M_仕入先営業所"
	xSql = xSql & " ON M_仕入先営業所.仕入先CD = M_ﾛｹｰｼｮﾝ.仕入先CD"
	xSql = xSql & " AND M_仕入先営業所.営業所CD = M_ﾛｹｰｼｮﾝ.営業所CD"
	xSql = xSql & " LEFT JOIN ("
	xSql = xSql &				" SELECT  仕入先CD,営業所CD,棚番,COUNT(業者食材CD) AS 件数"
	xSql = xSql &				" FROM M_ﾛｹｰｼｮﾝ設定"
	xSql = xSql &				" WHERE 仕入先CD = " & Clng(Session("wk_ComCD"))
	xSql = xSql &				" GROUP BY 仕入先CD,営業所CD,棚番) AS TBL_ﾛｹｰｼｮﾝ設定"
	xSql = xSql & " ON M_ﾛｹｰｼｮﾝ.仕入先CD = TBL_ﾛｹｰｼｮﾝ設定.仕入先CD"
	xSql = xSql & " AND M_ﾛｹｰｼｮﾝ.営業所CD = TBL_ﾛｹｰｼｮﾝ設定.営業所CD"
	xSql = xSql & " AND M_ﾛｹｰｼｮﾝ.棚番 = TBL_ﾛｹｰｼｮﾝ設定.棚番"
	xSql = xSql & " WHERE M_ﾛｹｰｼｮﾝ.仕入先CD = " & Clng(Session("wk_ComCD"))
	xSql = xSql & " AND   M_ﾛｹｰｼｮﾝ.営業所CD = " & Request("selEigyosho")
	xSql = xSql & " AND   M_ﾛｹｰｼｮﾝ.棚番 = " & Request("selLocation")
	Select Case cfMkArraySearchData(xSql,xCnt,apstrBeforeData,false)
		Case SQL_NG
		'ｴﾗｰ処理
			Call csOutputLogTxt(err.number, "afGetData:" & err.Description, "Error","gmfh40")
			Call asErrorHTML(SQL_NG)
			Exit Function
			
		Case SQL_DATA_NONE
		'ﾃﾞｰﾀ無し処理
			Call asErrorHTML(SQL_DATA_NONE)
			Exit Function		
	End Select
	
	
	'***** 複写先ﾃﾞｰﾀ取得 *****
	xSql = ""
	xSql = xSql & " SELECT"
	xSql = xSql & "  TBL_ﾛｹｰｼｮﾝ.仕入先CD"
	xSql = xSql & " ,TBL_ﾛｹｰｼｮﾝ.営業所CD"
'	xSql = xSql & " ,CASE WHEN M_仕入先営業所.営業所名称 IS NULL THEN '設定なし' ElSE M_仕入先営業所.営業所名称 END AS 営業所名称"
	xSql = xSql & " ,M_仕入先営業所.営業所名称"
	xSql = xSql & " ,TBL_ﾛｹｰｼｮﾝ.棚番"
	xSql = xSql & " ,TBL_ﾛｹｰｼｮﾝ.ﾛｹｰｼｮﾝ名称"
	xSql = xSql & " ,MAX(TBL_ﾛｹｰｼｮﾝ.食材FLG) AS 食材FLG"
	xSql = xSql & " ,COUNT(TBL_ﾛｹｰｼｮﾝ.業者食材CD) AS 件数"
	xSql = xSql & " FROM ("
	xSql = xSql & "  SELECT"
	xSql = xSql &       "   SUB_ﾛｹｰｼｮﾝ設定.仕入先CD"
	xSql = xSql &       "  ,SUB_ﾛｹｰｼｮﾝ設定.営業所CD"
	xSql = xSql &       "  ,SUB_ﾛｹｰｼｮﾝ設定.棚番"
	xSql = xSql &       "  ,SUB_ﾛｹｰｼｮﾝ設定.ﾛｹｰｼｮﾝ名称"
	xSql = xSql &       "  ,CASE WHEN MAIN_ﾛｹｰｼｮﾝ設定.業者食材CD IS NOT NULL THEN 1 ELSE 0 END AS 食材FLG"
	xSql = xSql &       "  ,SUB_ﾛｹｰｼｮﾝ設定.業者食材CD"
	xSql = xSql & "  FROM"
	xSql = xSql &       "  ("
	xSql = xSql &	      "  SELECT M_ﾛｹｰｼｮﾝ.仕入先CD,M_ﾛｹｰｼｮﾝ.営業所CD,M_ﾛｹｰｼｮﾝ.棚番,M_ﾛｹｰｼｮﾝ.ﾛｹｰｼｮﾝ名称,M_ﾛｹｰｼｮﾝ設定.業者食材CD"
	xSql = xSql &	      "  FROM M_ﾛｹｰｼｮﾝ"
	xSql = xSql &	      "  LEFT JOIN M_ﾛｹｰｼｮﾝ設定"
	xSql = xSql &	      "  ON M_ﾛｹｰｼｮﾝ.仕入先CD = M_ﾛｹｰｼｮﾝ設定.仕入先CD"
	xSql = xSql &	      "  AND M_ﾛｹｰｼｮﾝ.営業所CD = M_ﾛｹｰｼｮﾝ設定.営業所CD"
	xSql = xSql &	      "  AND M_ﾛｹｰｼｮﾝ.棚番 = M_ﾛｹｰｼｮﾝ設定.棚番"
	xSql = xSql &	      "  WHERE M_ﾛｹｰｼｮﾝ.仕入先CD = "& Clng(Session("wk_ComCD"))
	xSql = xSql &	      "  AND M_ﾛｹｰｼｮﾝ.営業所CD <> " & Request("selEigyosho")
	xSql = xSql &       "  ) AS SUB_ﾛｹｰｼｮﾝ設定"
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "  ("
	xSql = xSql &	      "  SELECT *"
	xSql = xSql &	      "  FROM M_ﾛｹｰｼｮﾝ設定"
	xSql = xSql &	      "  WHERE M_ﾛｹｰｼｮﾝ設定.仕入先CD = " & Clng(Session("wk_ComCD"))
	xSql = xSql &	      "  AND M_ﾛｹｰｼｮﾝ設定.営業所CD = " & Request("selEigyosho")
	xSql = xSql &	      "  AND M_ﾛｹｰｼｮﾝ設定.棚番 = " & Request("selLocation")
	xSql = xSql &       "  ) AS MAIN_ﾛｹｰｼｮﾝ設定"
	xSql = xSql & "  ON SUB_ﾛｹｰｼｮﾝ設定.業者食材CD = MAIN_ﾛｹｰｼｮﾝ設定.業者食材CD"
	xSql = xSql & " ) AS TBL_ﾛｹｰｼｮﾝ"
	xSql = xSql & " INNER JOIN "
	xSql = xSql &        " (SELECT 仕入先CD,営業所CD,営業所名称"
	xSql = xSql &        "  FROM M_仕入先営業所"
	xSql = xSql &        "  WHERE 仕入先CD = " & Clng(Session("wk_ComCD"))
	xSql = xSql &        "  UNION"
	xSql = xSql &        "  SELECT " & Clng(Session("wk_ComCD")) & " AS 仕入先CD , 0 AS 営業所CD , '設定無し' AS 営業所名称"
	xSql = xSql &        "  ) M_仕入先営業所"
	xSql = xSql & " ON M_仕入先営業所.仕入先CD = TBL_ﾛｹｰｼｮﾝ.仕入先CD"
	xSql = xSql & " AND M_仕入先営業所.営業所CD = TBL_ﾛｹｰｼｮﾝ.営業所CD"	
	'** 検索条件 **
	If Session("Wk_BrcCd") <> 0 Then
		'営業所ﾛｸﾞｲﾝ時
		xSql = xSql & " AND TBL_ﾛｹｰｼｮﾝ.営業所CD = " & Session("Wk_BrcCd")
	End If
	If Request("txtLocation") <> "" Then
		xSql = xSql & " WHERE TBL_ﾛｹｰｼｮﾝ.ﾛｹｰｼｮﾝ名称 LIKE '%" & Request("txtLocation") & "%'"
	End If
	xSql = xSql & " GROUP BY TBL_ﾛｹｰｼｮﾝ.仕入先CD,TBL_ﾛｹｰｼｮﾝ.営業所CD,TBL_ﾛｹｰｼｮﾝ.棚番,TBL_ﾛｹｰｼｮﾝ.ﾛｹｰｼｮﾝ名称,M_仕入先営業所.営業所名称"
	xSql = xSql & " ORDER BY TBL_ﾛｹｰｼｮﾝ.仕入先CD,TBL_ﾛｹｰｼｮﾝ.営業所CD,TBL_ﾛｹｰｼｮﾝ.棚番"	
	Select Case cfMkArraySearchData(xSql,xCnt,apstrAfterData,false)
		Case SQL_NG
		'ｴﾗｰ処理
			Call csOutputLogTxt(err.number, "afGetData:" & err.Description, "Error","gmfh40")
			Call asErrorHTML(SQL_NG)
			Exit Function
			
		Case SQL_DATA_NONE
		'ﾃﾞｰﾀ無し処理
			Call asErrorHTML(7)
			Exit Function
	End Select
	
	afGetData = True

End Function


Sub asEditHTML()
'************************************************************************
'*  関数名    : Sub asEditHTML()
'*  版数      : 001
'*  機能概要  : HTML文作成
'*  引数      : 無し
'*  戻り値    : 無し
'*  備考      :
'*  更新履歴　: 2010/11/24 Ver 001 版数を001とする  by 神田
'************************************************************************
Dim xIdx
Dim xBeforeCd
Dim xDisable

	'全選択ﾎﾞﾀﾝdisabledﾁｪｯｸ		※営業所単位で複数のﾛｹｰｼｮﾝが表示される場合は押下不可
	xBeforeCd = "-1"
	xDisable = ""
	For xIdx = 0 To Ubound(apstrAfterData,2)
		If Cstr(apstrAfterData(1,xIdx)) = xBeforeCd Then
			xDisable = "disabled"
		End If
		xBeforeCd = Cstr(apstrAfterData(1,xIdx))
	Next

%>
<body onload="parent.fraPopKensaku.frmPopKensaku.btnSearch.disabled=false;">
<form name="frmPopMeisai" action="meisai_pop.asp" method="POST" target="_self">
<center>
<table border="0" cellspacing="0" cellpadding="0" align="center" height="100%" width="100%">
<tr><td valign="top" align="center">
	<table border="0" cellspacing="0" cellpadding="0" align="center">
	<tr align="center"><td nowrap align="center">
		<!-- ﾎﾞﾀﾝ部 -->
		<table border="0" cellspacing="0" cellpadding="0" align="center" width="650px">
		<tr align="center">
			<td align="left" width="90px">
				<input type="button" value="全選択" name="btnAllChk" width="75" onclick="csChkChgVal(true);" <%=xDisable%>>
			</td>
			<td align="left" width="90px">
				<input type="button" value="全選択解除" name="btnNonChk" width="75" onclick="csChkChgVal(false);" <%=xDisable%>>
			</td>
			<td align="right" width="570px">
				<input type="button" value="登録" id=button1 name=button1 style="width:65px" 
				 onclick="if(afChk()){if(confirm('複写登録を実行しますが、よろしいですか？')==true){frmPopMeisai.submit();}};">
			</td>		
		</tr>
		<tr>
			<td align="right" colspan="3">
				<font color="red">※赤字で表示されているロケーションは複写元と同一食材を含みます</font>
			</td>
		</tr>
		</table>

		<!-- 複写元 -->
		<table border="1" cellspacing="1" cellpadding="1" align="center" width="750px">
		<tr align="center" bgcolor="<%=MASTER_TABLE_FIELD%>">
			<td nowrap colspan="4" bgcolor="<%=MASTER_TABLE_TITLE%>">
				<font color="white">複写元</font>
			</td>
		</tr>
		<tr align="center" bgcolor="<%=MASTER_TABLE_FIELD%>">
			<td nowrap align="center" width="25%" bgcolor="<%=MASTER_TABLE_TITLE%>">
				<font color="white">営業所名</font>
			</td>
			<!-- 営業所名 -->
			<td nowrap align="left" width="45%">
				<%=apstrBeforeData(0,0)%>
			</td>
			<td nowrap rowspan="2" align="center" width="20%" bgcolor="<%=MASTER_TABLE_TITLE%>">
				<font color="white">現行登録件数</font>
			</td>
			<td nowrap rowspan="2" align="center" width="10%">
				<%=apstrBeforeData(2,0)%>
			</td>
		</tr>
		<tr align="center" bgcolor="<%=MASTER_TABLE_FIELD%>">
			<td nowrap align="center" bgcolor="<%=MASTER_TABLE_TITLE%>">
				<font color="white">ロケーション名</font>
			</td>
			<td nowrap align="left">
				<%=apstrBeforeData(1,0)%>
			</td>
		</tr>

		<!-- 複写先 -->
		<tr align="center" bgcolor="<%=MASTER_TABLE_FIELD%>">
			<td nowrap colspan="4" bgcolor="<%=MASTER_TABLE_TITLE%>">
				<font color="white">複写先</font>
			</td>
		</tr>
		<tr align="center" bgcolor="<%=MASTER_TABLE_FIELD%>">
			<td nowrap align="center" width="25%" bgcolor="<%=MASTER_TABLE_TITLE%>">
				<font color="white">営業所名</font>
			</td>
			<td nowrap align="center" width="45%" bgcolor="<%=MASTER_TABLE_TITLE%>">
				<font color="white">ロケーション名</font>
			</td>
			<td nowrap align="center" width="20%" bgcolor="<%=MASTER_TABLE_TITLE%>">
				<font color="white">現行登録件数</font>
			</td>
			<td nowrap align="center" width="10%" bgcolor="<%=MASTER_TABLE_TITLE%>">
				<font color="white">選択</font>
			</td>
		<%For xIdx = 0 To Ubound(apstrAfterData,2)%>
		<tr align="center" bgcolor="<%=MASTER_TABLE_FIELD%>">
			<!-- 営業所名 -->
			<td nowrap align="left">
				<%=apstrAfterData(2,xIdx)%>
				<input type="hidden" name="hidEigyoCd" value="<%=apstrAfterData(1,xIdx)%>">
			</td>
			<!-- ﾛｹｰｼｮﾝ名 -->
			<td nowrap align="left">
			<%If Clng(apstrAfterData(5,xIdx)) = 1 Then%>
				<font color=red><%=apstrAfterData(4,xIdx)%></font>
			<%Else%>
				<%=apstrAfterData(4,xIdx)%>
			<%End If%>
				<input type="hidden" name="hidLocateNo" value="<%=apstrAfterData(3,xIdx)%>">
			</td>
			<!-- 現行登録件数 -->
			<td nowrap align="center">
				<%=apstrAfterData(6,xIdx)%>
			</td>
			<!-- 選択 -->
			<td nowrap align="center">
				<input type="checkbox" name="chkSentaku" value="1">
				<input type="hidden" name="hidChkbox" value="0">
				<input type="hidden" name="hidChkEigyo" value="<%=apstrAfterData(1,xIdx)%>">
			</td>
		</tr>
		<%Next%>
		</table>
		<p>
		<!-- ﾎﾞﾀﾝ部 -->
		<table border="0" cellspacing="0" cellpadding="0" align="center" width="650px">
		<tr align="center">
			<td align="left" width="90px">
				<input type="button" value="全選択" name="btnAllChk" width="75" onclick="csChkChgVal(true);" <%=xDisable%>>
			</td>
			<td align="left" width="90px">
				<input type="button" value="全選択解除" name="btnNonChk" width="75" onclick="csChkChgVal(false);" <%=xDisable%>>
			</td>
			<td align="right" width="570px">
				<input type="button" value="登録" id=button1 name=button1 style="width:65px" 
				 onclick="if(afChk()){if(confirm('複写登録を実行しますが、よろしいですか？')==true){frmPopMeisai.submit();}};">
			</td>		
		</tr>
		</table>
		<%'hidden項目%>
		<input type="hidden" name="hidPhase"	value="1">							<%'ﾌｪｰｽﾞ%>
		<input type="hidden" name="hidSelEigyo" value="<%=Request("selEigyosho")%>"><%'元ﾃﾞｰﾀ営業所CD%>
		<input type="hidden" name="hidSelLocate"value="<%=Request("selLocation")%>"><%'元ﾃﾞｰﾀﾛｹｰｼｮﾝ%>
	</td></tr>
	</table>
</td></tr>
</table>
</center>
</form>

<script Language="JavaScript">
<!--

//表示件数ｾｯﾄ
var jTo = <%=Ubound(apstrAfterData,2)%>;

//複写先チェック
function afChk(jEigyo){
var jIdx;
var jCnt = 0;
var jCntAll = 0;
var jBefore
	if(jTo == 0){
		if(frmPopMeisai.chkSentaku.checked == true){
			frmPopMeisai.hidChkbox.value = 1;
			return true;
		}else{
			frmPopMeisai.hidChkbox.value = 0;
		}
	}else{
		jBefore = frmPopMeisai.hidChkEigyo[0].value;
		for(jIdx=0; jIdx<=jTo; jIdx++){
			//前と同じ営業所だったら
			if(frmPopMeisai.hidChkEigyo[jIdx].value == jBefore){
				if(frmPopMeisai.chkSentaku[jIdx].checked == true){
					jCnt = jCnt + 1;
					jCntAll = jCntAll + 1;
					frmPopMeisai.hidChkbox[jIdx].value = 1;
				}else{
					frmPopMeisai.hidChkbox[jIdx].value = 0;
				}
				jBefore = frmPopMeisai.hidChkEigyo[jIdx].value
			}else{
				if(jCnt > 1){
					alert('1食材に対して、複数のロケーションを　\n設定することはできません');
					return false;
				}
				jCnt = 0;
				if(frmPopMeisai.chkSentaku[jIdx].checked == true){
					jCnt = jCnt + 1;
					jCntAll = jCntAll + 1;
					frmPopMeisai.hidChkbox[jIdx].value = 1;
				}else{
					frmPopMeisai.hidChkbox[jIdx].value = 0;
				}
				jBefore = frmPopMeisai.hidChkEigyo[jIdx].value
			}
		}
	}
	if(jCnt > 1){
		alert('1食材に対して、複数のロケーションを　\n設定することはできません');
		return false;
	}
	if(jCntAll == 0){
		alert("複写先を選択してください");
		return false;
	}
	return true;
}

-->
</script>

</body>
</html>
<%
'全選択・全選択解除処理
Call csChkChgVal("frmPopMeisai.chkSentaku")

End Sub


Function afUpdateData()
'************************************************************************
'*  関数名    : Function afUpdateData()
'*  版数      : 001
'*  機能概要  : ﾃﾞｰﾀ登録・更新
'*  引数      : 無し
'*  戻り値    : True:取得成功 / False:取得失敗
'*  備考      :
'*  更新履歴　: 2010/11/24 Ver 001 版数を001とする  by 神田
'************************************************************************
Dim xChkBox			'ﾁｪｯｸﾎﾞｯｸｽ値(1:ﾁｪｯｸ / 0:ﾁｪｯｸ無し)
Dim xhidEigyoCd		'営業所CD
Dim xhidLocateNo	'棚番(ﾛｹｰｼｮﾝ)
Dim xEigyoCd()		'ﾁｪｯｸ営業所CD
Dim xLocateNo()		'ﾁｪｯｸ棚番(ﾛｹｰｼｮﾝ)
Dim xShokuCd		'元ﾃﾞｰﾀ食材CD
Dim xKeepEigyo		'ﾙｰﾌﾟ用保持変数(営業CD)
Dim xIdx
Dim x2Idx
Dim xSql
Dim xCnt

On Error Resume Next

	afUpdateData = False

	xChkBox		 = Split(Request("hidChkbox"),",")
	xhidEigyoCd  = Split(Request("hidEigyoCd"),",")
	xhidLocateNo = Split(Request("hidLocateNo"),",")
	
	'配列再ｾｯﾄ(ﾁｪｯｸが付いた値のみｾﾚｸﾄ→配列に)
	x2Idx = 0
	For xIdx = 0 To Ubound(xChkBox)
		If Cstr(Trim(xChkBox(xIdx))) = "1" Then
			'営業所CD
			Redim Preserve xEigyoCd(x2Idx)
			xEigyoCd(x2Idx) = Cstr(Trim(xhidEigyoCd(xIdx)))
			'棚番(ﾛｹｰｼｮﾝ番号)
			Redim Preserve xLocateNo(x2Idx)
			xLocateNo(x2Idx) = Cstr(Trim(xhidLocateNo(xIdx)))
			x2Idx = x2Idx + 1
		End If
	Next

	'***** 元ﾃﾞｰﾀ(食材CD)取得 *****
	xSql = ""
	xSql = xSql & " SELECT 業者食材CD"
	xSql = xSql & " FROM M_ﾛｹｰｼｮﾝ設定"
	xSql = xSql & " WHERE 仕入先CD = " & Clng(Session("wk_ComCD"))
	xSql = xSql & " AND   営業所CD = " & Request("hidSelEigyo")
	xSql = xSql & " AND   棚番     = " & Request("hidSelLocate")
	Select Case cfMkArraySearchData(xSql,xCnt,apstrInsBfrData,false)
		Case SQL_NG
		'ｴﾗｰ処理
			Call csOutputLogTxt(err.number, "afUpdateData:" & err.Description, "Error","gmfh40")
			Call asErrorHTML(SQL_NG)
			Exit Function
			
		Case SQL_DATA_NONE
		'ﾃﾞｰﾀ無し処理
			xShokuCd = ""

		Case SQL_SUCCESS
		'ﾃﾞｰﾀ有り
			'元ﾃﾞｰﾀ食材CDのｾｯﾄ
			xShokuCd = ""
			For xIdx = 0 To Ubound(apstrInsBfrData,2)
				xShokuCd = xShokuCd & "'" & apstrInsBfrData(0,xIdx) & "',"
			Next
			xShokuCd = Left(xShokuCd,Len(xShokuCd)-1)
	End Select

	'***** 登録処理 *****
	objconn.BeginTrans
	xKeepEigyo = ""
	'1つでもﾁｪｯｸﾎﾞｯｸｽがﾁｪｯｸされている場合
	If x2Idx > 0 Then
		For xIdx = 0 To Ubound(xEigyoCd)
			'同一営業所で登録しているかﾁｪｯｸ
			If xEigyoCd(xIdx) <> xKeepEigyo Then
				'-- ﾁｪｯｸがついているものをdelete -----------
				xSql = ""
				xSql = xSql & " DELETE FROM M_ﾛｹｰｼｮﾝ設定"
				xSql = xSql & " WHERE 仕入先CD = " & Clng(Session("wk_ComCD"))
				xSql = xSql & " AND   営業所CD = " & xEigyoCd(xIdx)
				xSql = xSql & " AND   棚番     = " & xLocateNo(xIdx)
				objconn.execute xSql,xCnt
				If err<>0 Then
					objConn.RollbackTrans
					Call csOutputLogTxt(err.number, "afUpdateData:" & err.Description, "Error","gmfh40")
					Call asErrorHTML(SQL_NG)
					Exit Function
				End If
				Call csInsLog(1,xSql,xCnt,ERR,ERR.DESCRIPTION,FALSE)
				
				'↓↓食材ｺｰﾄﾞが存在するときのみ処理する
				If xShokuCd <> "" Then
					'-- 変更される食材をselect -----------------
					xSql = ""
					xSql = xSql & " SELECT M_ﾛｹｰｼｮﾝ設定.業者食材CD,M_業者企業食材.業者食材名称"
					xSql = xSql & " FROM M_ﾛｹｰｼｮﾝ設定"
					xSql = xSql & " LEFT JOIN M_業者企業食材"
					xSql = xSql & " ON M_ﾛｹｰｼｮﾝ設定.仕入先CD = M_業者企業食材.業者CD"
					xSql = xSql & " AND M_ﾛｹｰｼｮﾝ設定.業者食材CD = M_業者企業食材.業者食材CD"
					xSql = xSql & " WHERE M_ﾛｹｰｼｮﾝ設定.仕入先CD = " & Clng(Session("wk_ComCD"))
					xSql = xSql & " AND   M_ﾛｹｰｼｮﾝ設定.営業所CD = " & xEigyoCd(xIdx)
					xSql = xSql & " AND   M_ﾛｹｰｼｮﾝ設定.業者食材CD IN (" & xShokuCd & ")"
					Select Case cfMkArraySearchData(xSql,aplngDsplyCnt,apstrDsplyData,false)
						Case SQL_NG
						'ｴﾗｰ処理
							objConn.RollbackTrans
							Call csOutputLogTxt(err.number, "afUpdateData:" & err.Description, "Error","gmfh40")
							Call asErrorHTML(SQL_NG)
							Exit Function
					End Select

					'-- 変更される食材をdelete ----------------
					xSql = ""
					xSql = xSql & " DELETE FROM M_ﾛｹｰｼｮﾝ設定"
					xSql = xSql & " WHERE 仕入先CD = " & Clng(Session("wk_ComCD"))
					xSql = xSql & " AND   営業所CD = " & xEigyoCd(xIdx)
					xSql = xSql & " AND   業者食材CD IN (" & xShokuCd & ")"
					objconn.execute xSql,xCnt
					If err<>0 Then
						objConn.RollbackTrans
						Call csOutputLogTxt(err.number, "afUpdateData:" & err.Description, "Error","gmfh40")
						Call asErrorHTML(SQL_NG)
						Exit Function
					End If
					Call csInsLog(1,xSql,xCnt,ERR,ERR.DESCRIPTION,FALSE)
				End If
				
				'-- 元ﾃﾞｰﾀを複写先にinsert ---------------
				xSql = ""
				xSql = xSql & " INSERT INTO M_ﾛｹｰｼｮﾝ設定"
				xSql = xSql & " SELECT "
				xSql = xSql       & Clng(Session("wk_ComCD")) & " AS 仕入先CD"
				xSql = xSql & "," & xEigyoCd(xIdx) & " AS 営業所CD"
				xSql = xSql & "," & xLocateNo(xIdx) & " AS 棚番"
				xSql = xSql & ",業者食材CD"
				xSql = xSql & ",'" & Session("LogonID") & "' AS ﾕｰｻﾞID"
				xSql = xSql & ",'" & cfSetdatetime() & "' AS 更新日時"
				xSql = xSql & " FROM M_ﾛｹｰｼｮﾝ設定"
				xSql = xSql & " WHERE 仕入先CD = " & Clng(Session("wk_ComCD"))
				xSql = xSql & " AND   営業所CD = " & Request("hidSelEigyo")
				xSql = xSql & " AND   棚番 = " & Request("hidSelLocate")
				objconn.execute xSql,xCnt
				If err<>0 Then
					objConn.RollbackTrans
					Call csOutputLogTxt(err.number, "afUpdateData:" & err.Description, "Error","gmfh40")
					Call asErrorHTML(SQL_NG)
					Exit Function
				End If
				Call csInsLog(1,xSql,xCnt,ERR,ERR.DESCRIPTION,FALSE)
			
			Else
				objConn.RollbackTrans
				Call asErrorHTML(9)
				Exit Function
			End If
			xKeepEigyo = xEigyoCd(xIdx)
		Next
	End If
	objConn.CommitTrans

	afUpdateData = True

End Function

Sub asErrorHTML(xMsgCd)
'************************************************************************
'*  関数名　　: Sub asErrorHTML() 
'*  版数　　　: 001
'*  機能概要　: ｴﾗｰ＆終了時HTML文作成
'*  引数　　　: xMsgCd:ｴﾗｰﾒｯｾｰｼﾞｺｰﾄﾞ
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2010/11/24 Ver 001 版数を001とする  by 神田
'************************************************************************
Dim xErrMsg  'ｴﾗｰﾒｯｾｰｼﾞ
Dim xIdx
	
	'エラー分別
	Select Case xMsgCd
		Case SQL_DATA_NONE
			xErrMsg = "検索データはありませんでした"
		Case SQL_NG
			xErrMsg = "処理がタイムアウトになりました</br>時間をおいて再度実行してください"
		Case 7
			xErrMsg = "ロケーションマスタ、または営業所マスタに必要なデータが存在しませんでした"
		Case 9
			xErrMsg = "1食材に対して複数のロケーションを設定することはできません"
		Case 99
			If aplngDsplyCnt > 0 Then
				xErrMsg = "複写登録が完了しました(以下の食材のロケーションが変更されました)"
			Else
				xErrMsg = "複写登録が完了しました"
			End If
	End Select	
%>
	
<body onload="parent.fraPopKensaku.frmPopKensaku.btnSearch.disabled=false;">
<form name=frmErrMeisai>
<center>
<table border="0" cellspacing="0" cellpadding="0" align="center" height="100%" width="100%">
<tr><td>
	<table border="0" cellspacing="0" cellpadding="0" align="center">
		<tr align="center">
			<td nowrap align="center">
				<font color="red" ><strong><%=xErrMsg%><strong></font>
			</td>
		</tr>
	</table>
<%If aplngDsplyCnt > 0 Then	'変更食材有りの場合%>
	<p>
	<table border="0" cellspacing="0" cellpadding="0" align="center">
	<%For xIdx = 0 To Ubound(apstrDsplyData,2)	'登録完了ﾒｯｾｰｼﾞ%>
		<tr align="center">
			<td nowrap width="20%"></td>
			<td nowrap align="left" width="25%">
				<font color="red" >
				<strong>食材CD：<%=apstrDsplyData(0,xIdx)%></strong>
				</font>
			</td>
			<td nowrap width="5%"></td>
			<td nowrap align="left" width="50%">
				<font color="red" >
				<strong>食材名称：<%=apstrDsplyData(1,xIdx)%></strong>
				</font>
			</td>
		</tr>
	<%Next%>
	</table>
<%End If%>
</td></tr>
</table>
</center>
</form>
</body>
</html>

<%
End Sub
%>