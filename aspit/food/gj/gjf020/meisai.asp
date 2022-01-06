<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp"-->
<!--#INCLUDE FILE="common.asp"-->
<% 
'************************************************************************
'*  ファイル名  : meisai.asp
'*  機能概要    : 明細画面を表示
'*  備考        :
'*  更新履歴    : 2001/01/23 Ver 001 版数を001とする  by 山本
'*              : 2001/04/17 Ver 002 METAﾀｸﾞの位置変更　by 林田
'*              : 2008/04/19 Rev 8.4.19 ActiveReport2化に伴いログ出力など追加 by 安倍
'*              : 2009/02/20 Rev 9.2.20 gjf010にて作成のﾜｰｸより表示するよう変更 by 大庭
'*              : Rev.11.6.22 CK在庫管理対応 by 田坂
'*              : Rev.12.2.3  明細表示ボタンの制御処理追加 by 土井
'*              : Rev 12.9.12 発注コメント機能追加対応 by tamura
'*              : Rev 22.1.5   No.265 ASPIT売上・在庫棚卸・損益機能のマルチブラウザ対応（優先度：中）（s-1126） by 吉村
'************************************************************************
	
	'■ 変数宣言
	Dim apintErrCd
    Dim agstrHattyubi   '発注日　
    Dim aglngKigyoCd    '企業コード
    Dim agstrTblData()
	Dim aglngDataTotal      '検索データトータル件数
    Dim agintSelectKigyo    '第一画面での選択企業
    Dim aglngEigyouCd		'営業所コード
    Dim agSakuseiYmd    
	Dim apintHattyuCommentUseFlg	'発注コメント使用可否 (0:使用しない 1or2:使用する) 仕入先ログイン時のみ使用
	
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = REFER_STYLESHEET %>">
</head>
<script type="text/javascript" language="javascript">
<!--
	history.forward();

	function asjSaikensakuOn() {
	    switch ('<%=SESSION("PROCID")%>') {
	        case '<%=P_CON_PROGRAM_ID_SHIIRE%>':
	            //再検索ボタン有効化
	            parent.fraCommand.document.saikensakuimg.removeAttribute("disabled");
	            parent.fraCommand.document.saikensakuimg.src = "../images/kensaku.gif";
	            //明細表示ボタン有効化
	            parent.fraCommand.document.meisaiimg.removeAttribute("disabled");
	            parent.fraCommand.document.meisaiimg.src = "../images/meisai.gif";
	    }
	}
-->
</script>
<%
	'主処理
	Call asMain

Sub asMain()

    Call csChkChgVal("document.frmMeisai.chkSyoukai")
	
	'セッションチェック
	If Not cfSessionChk Then Exit Sub
	
	'引継値、ｾｯｼｮﾝ値の取得
	aglngKigyoCd     = Session("wk_ComCD")	'仕入先CD
	aglngEigyouCd    = Session("wk_BrcCD")	'営業所CD
	agintSelectKigyo = Request("hidSelectKigyoCd")
	agstrHattyubi    = Request("hidHattyubi")
	agSakuseiYmd     = Request("hidSakusei")
	if Trim(request("hidHattyuCommentKubun")) <> "" then
		apintHattyuCommentUseFlg = cint(request("hidHattyuCommentKubun"))
	else
		apintHattyuCommentUseFlg = 0
	end if
	
	If Request("hidSaikensaku") Then
		'再検索処理
		Call afSearchAgain()
	End If
	
	'明細表示
	Call MeisaiHTML

End Sub

'************************************************************************
'*  関数名　　: Sub MeisaiHTML() 
'*  版数　　　: 001
'*  機能概要　: 明細表示のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/01/23 Ver 001 版数を001とする  by 山本
'*            : 2009/02/20 Rev 9.2.20 ｽﾄｱﾄﾞ→gjf010にて作成のﾜｰｸより表示するよう変更 by 大庭
'*            : Rev.11.6.22 CK在庫管理対応 by 田坂
'*			　: Rev 12.9.12 発注コメント機能追加対応 by tamura
'************************************************************************
Sub MeisaiHTML()
	Dim xSql
	
On Error Resume Next

	'表示ﾃﾞｰﾀ取得
	xSql = "select 店舗CD,店舗名称,case when 受注ﾌﾗｸﾞ=0 then '×' else '○' end,受注件数,受注金額,受注対象ﾌﾗｸﾞ "
	if apintHattyuCommentUseFlg > 0 then
		xSql = xSql & ",発注ｺﾒﾝﾄ表示区分 "
	end if
	xSql = xSql & "FROM WJ_受注確定照会_店舗 "
	xSql = xSql & "where SESSIONID='" & session.SessionID  & "'"
	xSql = xSql & "  and 作成日時='" & agSakuseiYmd & "'"
	xSql = xSql & "  and 企業CD=" & agintSelectKigyo
	'SQL実行
	Select Case cfMkArraySearchData(xSql, aglngDataTotal, agstrTblData, True)
		Case SQL_NG
			'エラー
            Call asOutputLogTxt("MeisaiHTML","meisai.asp",xSql)
			Call ErrorHTML(P_CON_ERR_DATABASE_ERROR)
		Case SQL_DATA_NONE,SQL_DATA_DEL
			'データ無し処理
			Call ErrorHTML(1)
		Case Else
			'HTML文作成
			Call KekkaTbl()
	End Select
	
End Sub

'************************************************************************
'*  関数名　　: Sub KekkaTbl() 
'*  版数　　　: 001
'*  機能概要　: 検索結果のテーブルHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/01/23 Ver 001 版数を001とする  by 山本
'*            : 2009/02/20 Rev 9.2.20 gjf010にて作成のﾜｰｸより表示するよう変更 by 大庭
'*            : Rev.11.6.22 CK在庫管理対応 by 田坂
'*　          : Rev.12.2.3  明細表示ボタンの制御処理追加 by 土井
'*			　: Rev 12.9.12 発注コメント機能追加対応 by tamura
'************************************************************************
Sub KekkaTbl()
	Dim xIdx
	Dim xColor

%>
<body onload="asjSaikensakuOn();">
<form action="crw.asp" method="post" name="frmMeisai" target="RptWin">
	<input type="hidden" name="hidSelectKigyoCd" value="<%= Request("hidSelectKigyoCd")%>">
	<input type="hidden" name="hidHattyubi"      value="<%= Request("hidHattyubi")%>">
	<input type="hidden" name="hidKigyouNm"      value="<%= Request("hidKigyouNm")%>">
	<input type="hidden" name="hidrdoJyoken"     value="<%= Request("hidrdoJyoken")%>">
	<input type="hidden" name="selKamoku"		 value="<%= Request("selKamoku")%>">
	<input type="hidden" name="hidChgPage"       value="<%= Request("radChgPage")%>">
	<input type="hidden" name="hidHattyuCommentChkFlg"       value="<%= Request("hidHattyuCommentChkFlg")%>">
	<table width="260px" height="30px" ALIGN="center">
	<tr>
		<td align="center">
			<td nowrap width="130px" align="center">
				<input type="button" name="btnAllSelect" style="width:80px;" value="全選択" onclick="csChkChgVal(true);">
			</td>
			<td nowrap width="130px" align="center">
				<input type="button" name="btnCancel" style="width:80px;" value="選択解除" onclick="csChkChgVal(false);">
			</td>
		</td>
	</tr>
	</table>
<%
	If Request("hidSaikensaku") And Request("selKamoku") <> "NOSELECT" Then
%>
	<table width="665px" height="26px" ALIGN="center" CELLSPACING="1" CELLPADDING="2" bordercolor=<% = REFER_TABLE_BORDERCOLOR %> bordercolordark=<% = REFER_TABLE_BORDERCOLORDARK %> bordercolorlight=<% = REFER_TABLE_BORDERCOLORLIGHT %> align="center">	
	<tr>
		<td><font color="red">※科目で絞り込みされています。</font></td>
	</tr>
	</table>
<%
	End If
%>
	<table width="665px" height="26px" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor=<% = REFER_TABLE_BORDERCOLOR %> bordercolordark=<% = REFER_TABLE_BORDERCOLORDARK %> bordercolorlight=<% = REFER_TABLE_BORDERCOLORLIGHT %> align="center">	
	<tr>
		<td nowrap width="70px"  height="26px" bgcolor=<% = REFER_TABLE_TITLE %> ALIGN="center"><font color="white">明細照会</font></td>
		<td nowrap width="70px"  height="26px" bgcolor=<% = REFER_TABLE_TITLE %> ALIGN="center"><font color="white">店舗コード</font></td>
		<td nowrap width="285px" height="26px" bgcolor=<% = REFER_TABLE_TITLE %> ALIGN="center"><font color="white">店舗名</font></td>
		<td nowrap width="70px"  height="26px" bgcolor=<% = REFER_TABLE_TITLE %> ALIGN="center"><font color="white">受注状況</font></td>
		<td nowrap width="70px"  height="26px" bgcolor=<% = REFER_TABLE_TITLE %> ALIGN="center"><font color="white">受注件数</font></td>
		<td nowrap width="100px" height="26px" bgcolor=<% = REFER_TABLE_TITLE %> ALIGN="center"><font color="white">受注金額</font></td>
		<%if apintHattyuCommentUseFlg > 0 then%>
			<td nowrap width="80px"  height="26px" bgcolor=<% = REFER_TABLE_TITLE %> ALIGN="center"><font color="white">発注コメント</font></td>
		<%end if%>
	</tr>
	<%For xIdx = 0 To UBound(agstrTblData,2)%>
	<%
	If CLng(agstrTblData(5,xIdx)) = 0 Then '受注対象ﾌﾗｸﾞ
		xColor = REFER_TABLE_FIELD
	Else
		xColor = "#fcfcb1" '今日発注対象の店舗は濃い色で表示
	End If
	%>
	<tr>
		<td noWrap width="70px"  height="26px" bgcolor=<% = xColor %> ALIGN="center"><input type="checkbox" checked name="chkSyoukai" align="center" value=<%=agstrTblData(0,xIdx)%>></td>
		<td noWrap width="70px"  height="26px" bgcolor=<% = xColor %> ALIGN="right"><%= cfSetSpace(agstrTblData(0,xIdx)) %></td>
		<td noWrap width="285px" height="26px" bgcolor=<% = xColor %> ALIGN="left"><%= cfSetSpace(agstrTblData(1,xIdx)) %></td>
		<td noWrap width="70px"  height="26px" bgcolor=<% = xColor %> ALIGN="center"><%= cfSetSpace(agstrTblData(2,xIdx)) %></td>
		<td noWrap width="70px"  height="26px" bgcolor=<% = xColor %> ALIGN="right"><%= cfSetSpace(formatnumber(agstrTblData(3,xIdx),0,-1,0,-1)) %></td>
		<td noWrap width="100px" height="26px" bgcolor=<% = xColor %> ALIGN="right"><%= cfSetSpace(formatnumber(agstrTblData(4,xIdx),0,-1,0,-1)) %></td>
		<%if apintHattyuCommentUseFlg > 0 then%>
			<td noWrap width="80px" height="26px" bgcolor=<% = REFER_TABLE_FIELD %> ALIGN="center">
			<%if cint(agstrTblData(6,xIdx)) = 2 then%>
				有
			<%else%>
				&nbsp;
			<%end if%>
		<%end if%>
	</tr>
	<%Next%>
</table>
	<!-- Rev 12.2.3 表示完了 -->
	<input type="hidden" name="hidDataChk"       value="1">
</form>
</body>
</html>
<%
End Sub

'************************************************************************
'*  関数名　　: Sub ErrorHTML() 
'*  版数　　　: 001
'*  機能概要　: DBエラー時のHTML文作成
'*  引数　　　: vErrCd : エラーコード
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　:2001/01/23 Ver 001 版数を001とする  by 山本
'*  更新履歴　:Rev.11.6.22 CK在庫管理対応 by 田坂
'************************************************************************
Sub ErrorHTML(vErrCd)
	Dim xMsg
	
	Select Case vErrCd
		Case 1
			xMsg = "検索データはありませんでした"
		Case P_CON_ERR_DATABASE_ERROR
			xMsg = "処理がタイムアウトになりました</br>時間をおいて再度実行してください"
	End Select
%>
<body>
<center>
<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
<tr align="center">
	<td nowrap align="center">
		<font color="red"><strong>処理がタイムアウトになりました</br>時間をおいて再度実行してください</strong></font>
	</td>
</tr>
</table>
</center>
</body>
</html>
<%
End Sub

'************************************************************************
'*  関数名		: afSearchAgain
'*  機能概要	: 再検索処理
'*  引数		: 無し
'*  戻り値		: True:成功 False:失敗
'*  備考		: 
'*  更新履歴	: Rev.11.6.22 CK在庫管理対応 by 田坂
'*				: Rev 12.9.12 発注コメント機能追加対応 by tamura
'************************************************************************
Function afSearchAgain()
	Dim xSql
	dim xJyouken	'日付指定(受注日指定or納品日指定)
	Dim xKamokuCD	'科目CD

	afSearchAgain = False 

On Error Resume Next

	'DB接続
	If Not(cfConnectDatabase) Then
		Call csOutputLogTxt(err.number, "afSearchAgain(meisai.asp):DB接続ｴﾗｰ", "Error", SESSION("PROCID"))
		Call asErrorHTML(P_CON_ERR_DATABASE_ERROR)
		Exit Function
	End If

	'同じセッションのワーク削除
	xSql = ""
	xSql = xSql & " DELETE "
	xSql = xSql & " FROM"
	xSql = xSql & "     WJ_受注確定照会_企業 "
	xSql = xSql & " WHERE"
	xSql = xSql & "     SESSIONID = '" & Session.SessionID & "'"
	objConn.execute xSql
	if ERR.NUMBER <> 0 Then
		Call cfCloseDatabase
		Call asOutputLogTxt("afSearchAgain","meisai.asp",xSql)
		Call ErrorHTML(P_CON_ERR_DATABASE_ERROR)
		Exit Function
	end if

	'作成日時
	agSakuseiYmd = cfSetDatetime()
	'日付指定(受注日指定or納品日指定)
	xJyouken  = CInt(Trim(CStr(Request("hidrdoJyoken"))))
	'科目CD
	xKamokuCD = Request("selKamoku")
	
	'SQL作成
	xSql = ""
	xSql = xSql & "INSERT INTO WJ_受注確定照会_店舗"
	xSql = xSql & "     ( SESSIONID"
	xSql = xSql & "     , 作成日時"
	xSql = xSql & "     , 企業CD"
	xSql = xSql & "     , 企業名称"
	xSql = xSql & "     , 店舗CD"
	xSql = xSql & "     , 店舗名称"
	xSql = xSql & "     , 締時間"
	xSql = xSql & "     , 標準締時間"
	xSql = xSql & "     , 受注件数"
	xSql = xSql & "     , 受注金額"
	xSql = xSql & "     , 受注ﾌﾗｸﾞ"
	xSql = xSql & "     , 受注対象ﾌﾗｸﾞ"
	xSql = xSql & "     , ﾀﾞｳﾝﾛｰﾄﾞ区分"
	xSql = xSql & "     , ﾁｪｯｸﾌﾗｸﾞ "
	'発注コメント使用可能時のみ
	if apintHattyuCommentUseFlg > 0 then
		xSql = xSql & "     , 発注ｺﾒﾝﾄ表示区分 "
	end if
	xSql = xSql & "     ) "
	xSql = xSql & "SELECT '" & Session.SessionID & "'"
	xSql = xSql & "     , '" & agSakuseiYmd & "'"
	xSql = xSql & "     , M_企業仕入先.企業CD"
	xSql = xSql & "     , M_企業.企業略称"
	xSql = xSql & "     , M_店舗仕入先選択.店舗CD"
	xSql = xSql & "     , M_店舗.店舗名称"
	xSql = xSql & "     , CASE WHEN " & xJyouken & " = 0 THEN H_発注締管理F.発注締時間 ELSE '' END AS 締時間"	
	xSql = xSql & "     , M_企業仕入先.発注締時間 AS 標準締時間"
	xSql = xSql & "     , IsNull(受注件数, 0) AS 受注件数"
	xSql = xSql & "     , IsNull(受注金額, 0) AS 受注金額"
	xSql = xSql & "     , CASE WHEN IsNull(受注件数, 0) = 0 THEN 0 ELSE 1 END AS ﾌﾗｸﾞ"
	xSql = xSql & "     , 0 AS 受注対象ﾌﾗｸﾞ"
	xSql = xSql & "     , 1 AS ﾀﾞｳﾝﾛｰﾄﾞ区分"
	xSql = xSql & "     , IsNull(chk_Cd, 0)"
	'発注コメント使用可能時のみ
	if apintHattyuCommentUseFlg > 0 then
		xSql = xSql & "     , (CASE WHEN M_取引設定.発注時ｺﾒﾝﾄ使用区分 IS NULL THEN 0 ELSE (CASE WHEN H_発注コメントF.企業CD IS NULL THEN 1 ELSE 2 END) END) AS 発注ｺﾒﾝﾄ表示区分 "
	end if
	xSql = xSql & "  FROM (SELECT 企業CD,仕入先CD,発注締時間 FROM M_企業仕入先 WHERE M_企業仕入先.仕入先CD = " & aglngKigyoCd
	xSql = xSql & "       ) AS M_企業仕入先"
	xSql = xSql & " INNER JOIN"
	xSql = xSql & "       (SELECT * FROM M_店舗仕入先選択 WHERE 仕入先CD=" & aglngKigyoCd
	xSql = xSql & "       ) AS M_店舗仕入先選択"
	xSql = xSql & "	   ON M_企業仕入先.企業CD = M_店舗仕入先選択.企業CD"
	xSql = xSql & "   AND M_企業仕入先.仕入先CD = M_店舗仕入先選択.仕入先CD"
	xSql = xSql & " INNER JOIN"
	xSql = xSql & "       M_企業"
	xSql = xSql & "    ON M_企業仕入先.企業CD = M_企業.企業CD"
	xSql = xSql & " INNER JOIN"
	xSql = xSql & "       M_店舗"
	xSql = xSql & "    ON M_店舗仕入先選択.企業CD = M_店舗.企業CD"
	xSql = xSql & "   AND M_店舗仕入先選択.店舗CD = M_店舗.店舗CD"		
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       (SELECT 企業CD,仕入先CD, 発注締時間 FROM H_発注締管理F WHERE 発注締日 = '" & agstrHattyubi& "'"
	xSql = xSql & "       ) H_発注締管理F"
	xSql = xSql & "    ON M_企業仕入先.企業CD = H_発注締管理F.企業CD"
	xSql = xSql & "   AND M_企業仕入先.仕入先CD = H_発注締管理F.仕入先CD"
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       (SELECT 企業CD,店舗CD,仕入先CD,営業所CD,0 as chk_Cd FROM M_仕入先営業所設定 WHERE 仕入先CD =" & aglngKigyoCd
	xSql = xSql & "            UNION"
	xSql = xSql & "        SELECT S_入出荷予定伝票HF.企業CD,S_入出荷予定伝票HF.店舗CD,S_入出荷予定伝票HF.仕入先CD,仕入先営業所CD as 営業所CD,1 as chk_Cd "
	xSql = xSql & " 		 FROM S_入出荷予定伝票HF ,M_仕入先営業所設定"
	xSql = xSql & " 		WHERE S_入出荷予定伝票HF.仕入先CD =" & aglngKigyoCd
	if xJyouken = 0 then '受注日
		xSql = xSql & "       AND 発注日 = '" & agstrHattyubi& "'"
	else						'納品日
		xSql = xSql & "       AND 仕入日 = '" & agstrHattyubi& "'"
		xSql = xSql & "       AND 発注日 <> '' AND 発注日 is Not Null"
	end if
	xSql = xSql & "           AND 仕入先営業所CD =" & aglngEigyouCd
	xSql = xSql & "           AND S_入出荷予定伝票HF.企業CD=M_仕入先営業所設定.企業CD"
	xSql = xSql & "           AND S_入出荷予定伝票HF.店舗CD=M_仕入先営業所設定.店舗CD"
	xSql = xSql & "           AND S_入出荷予定伝票HF.仕入先CD=M_仕入先営業所設定.仕入先CD"
	xSql = xSql & "           AND S_入出荷予定伝票HF.仕入先営業所CD<>M_仕入先営業所設定.営業所CD"
	xSql = xSql & "       ) TMP_営業所"
	xSql = xSql & "    ON M_店舗仕入先選択.企業CD = TMP_営業所.企業CD"
	xSql = xSql & "   AND M_店舗仕入先選択.店舗CD = TMP_営業所.店舗CD"
	xSql = xSql & "   AND M_店舗仕入先選択.仕入先CD = TMP_営業所.仕入先CD"
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       (SELECT 企業CD, 店舗CD, 仕入先CD,SUM(明細件数) AS 受注件数,SUM(伝票合計金額) AS 受注金額"
	xSql = xSql & " 		   FROM S_入出荷予定伝票HF"
	xSql = xSql & " 		   WHERE 仕入先CD=" & aglngKigyoCd
	xSql = xSql & " 			 AND 仕入先営業所CD =" & aglngEigyouCd
	if xJyouken = 0 then '受注日
		xSql = xSql & " 		 AND 発注日 = '" & agstrHattyubi& "'"
	else						'納品日
		xSql = xSql & " 		 AND 仕入日 = '" & agstrHattyubi& "'"
		xSql = xSql & " 		 AND 発注日 <> '' AND 発注日 is Not Null"
	end if
	If xKamokuCD <> "NOSELECT" Then
		xSql = xSql & " 		 AND 科目CD = " & xKamokuCD
	End If
	xSql = xSql & " 			 GROUP BY 企業CD, 店舗CD, 仕入先CD"
	xSql = xSql & "       ) AS 入出荷予定伝票HF"
	xSql = xSql & "    ON M_店舗仕入先選択.企業CD = 入出荷予定伝票HF.企業CD"
	xSql = xSql & "   AND M_店舗仕入先選択.店舗CD = 入出荷予定伝票HF.店舗CD"
	xSql = xSql & "   AND M_店舗仕入先選択.仕入先CD = 入出荷予定伝票HF.仕入先CD"
	'発注コメント使用可能時のみ
	if apintHattyuCommentUseFlg > 0 then
		xSql = xSql & " LEFT JOIN"
		xSql = xSql & "       M_取引設定"
		xSql = xSql & "    ON M_取引設定.企業CD = M_企業仕入先.企業CD"
		xSql = xSql & "   AND M_取引設定.仕入先CD = M_企業仕入先.仕入先CD"
		xSql = xSql & " LEFT JOIN"
		xSql = xSql & "       (SELECT * FROM H_発注コメントF "
		xSql = xSql & "				WHERE H_発注コメントF.仕入先CD = " & aglngKigyoCd
		if xJyouken = 0 then
			xSql = xSql & "			AND H_発注コメントF.発注日 = '" & agstrHattyubi & "'"
		else
			xSql = xSql & "			AND H_発注コメントF.納品日 = '" & agstrHattyubi & "'"
		end if
		xSql = xSql & "				AND H_発注コメントF.締フラグ = 1"
		xSql = xSql & "		  ) AS H_発注コメントF "
		xSql = xSql & "    ON H_発注コメントF.企業CD = M_取引設定.企業CD"
		xSql = xSql & "   AND H_発注コメントF.店舗CD = M_店舗仕入先選択.店舗CD "
		xSql = xSql & "   AND H_発注コメントF.仕入先CD = M_取引設定.仕入先CD"
		if aglngEigyouCd = 0 then    
			xSql = xSql & "   AND H_発注コメントF.営業所CD = 0 "
		else
			xSql = xSql & "   AND H_発注コメントF.営業所CD = TMP_営業所.営業所CD "
		end if
	end if
	if aglngEigyouCd = 0 then     '営業所CD=0
		xSql = xSql & " WHERE (TMP_営業所.営業所CD is null or TMP_営業所.CHK_CD = 1)"
	else
		xSql = xSql & " WHERE (TMP_営業所.営業所CD = " & aglngEigyouCd & " or TMP_営業所.CHK_CD = 1)"
	end if
	'発注コメント使用可能時のみ
	if apintHattyuCommentUseFlg > 0 then
		xSql = xSql & " GROUP BY M_企業仕入先.企業CD, M_企業.企業略称, M_店舗仕入先選択.店舗CD, M_店舗.店舗名称 "
		xSql = xSql & " , H_発注締管理F.発注締時間, M_企業仕入先.発注締時間 , 受注件数,受注金額,受注件数,chk_Cd "
		xSql = xSql & " ,M_取引設定.発注時ｺﾒﾝﾄ使用区分 , H_発注コメントF.企業CD "
	end if	
	xSql = xSql & " ORDER BY M_企業仕入先.企業CD"
	'SQL実行
	objConn.execute xSql
	If err <> 0 Then
		Call cfCloseDatabase
		Call asOutputLogTxt("afSearchAgain","meisai.asp",xSql)
		Call ErrorHTML(P_CON_ERR_DATABASE_ERROR)
		Exit Function
	End If
	
	'DB接続解除
	Call cfCloseDatabase

	'正常終了
	afSearchAgain = True

End Function
%>
