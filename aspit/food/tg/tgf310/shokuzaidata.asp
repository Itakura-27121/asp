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
'*  ファイル名　  : Shokuzai.asp
'*  版数　　　　　: 002
'*  機能概要　　　: 業者企業食材マスタから食材データ画面を作成
'*  備考　　　　　:
'*  更新履歴　　　: 2006/02/15 Ver 001 版数を001とする  toho大森
'*                : 2010/06/04 Rev 10.6.4 単価設定機能追加対応:ﾛｸﾞ出力機能追加 by宮本
'*                : Rev 13.11.01 配送ﾊﾟﾀｰﾝ追加・在庫ファイル更新判定追加 by minenaga
'*			  　  : Rev 22.4.18   No.224 在庫棚卸管理システムにおける本部単価関連項目の表示改修（s-1098）by 横尾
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
	
//-->
</script>

</head>

<%
Dim agstrSessionID		'セッションID
Dim agstrSysDate		'システム日付

Dim aglngKigyoCd		'引継企業コード

Dim aglngMotoTenpoCd	'振替元店舗コード
Dim aglngMotoBumonCd	'振替元部門コード
Dim aglngKamokuCd		'科目コード
Dim aglngShiireCd		'仕入先コード
Dim agstrShimejikan		'締め時間
Dim aglngShokuzaiCd		'食材コード
Dim agstrShokuzaiNm		'食材名称
Dim agstrFurikaebi		'振替日
Dim agstrKirikaeJikan	'発注日切替時間
Dim aglngGyoshokuCd		'業者食材コード
Dim apKamokuNm			'科目名称

Dim aglngSakiChikuCd	'振替先地区CD
Dim aglngSakiGyotaiCd	'振替先業態CD
Dim aglngSakiTenpoCd    '振替先店舗CD
Dim aglngSakiBumonCd    '振替先部門CD

'Rev 13.11.01 配送ﾊﾟﾀｰﾝ追加
Dim aglngHaisoPattern   '配送ﾊﾟﾀｰﾝCD

Dim agstrDataTbl()		'保存配列
Dim agintDataCnt		'保存配列・件数
Dim agstrDataTbl2()		'保存配列
Dim agintDataCnt2		'保存配列・件数
Dim agstrDataTbl3()		'保存配列
Dim agintDataCnt3		'保存配列・件数
Dim agstrSql			'SQL文
Dim agstrMsg			'エラーメッセージ
Dim aglngFurikaeTankaHyoujiSeigyoFlg  '振替機能本部単価表示制御ﾌﾗｸﾞ


	'メイン
	call Main
	call cfChgNumToStr

Sub Main()
'************************************************************************
'*  関数名　　: sub Main()
'*  版数　　　: 001
'*  機能概要　: メイン処理
'*  引数　　　: 無し
'*  戻り値　　: 
'*  備考　　　:
'*  更新履歴　: 2006/02/15 Ver 001 版数を001とする  toho大森
'************************************************************************


	'セッションチェック
	if not cfSessionChk then exit sub

	'引継情報を変数に格納 
    agstrSessionID  = Session.SessionID				'セッションID
    'システム日付取得
    agstrSysDate = cfSetDatetime()					'作成日付

	aglngKigyoCd	= Session("Wk_ComCd")			'企業コード
	aglngMotoTenpoCd= Request("selMotoTenpo")		'振替元店舗コード
	aglngMotoBumonCd= Request("selMotoBumon")		'振替元部門コード
	aglngKamokuCd	= Request("selKamoku")			'科目コード
	aglngShiireCd	= Request("hidShiireCd")		'仕入先コード
	aglngShokuzaiCd	= Request("hidShokuzaiCd")		'食材コード
	agstrShokuzaiNm	= Request("hidShokuzaiNm")		'食材名称
	agstrFurikaebi	= Request("hidFurikaebi")		'振替日
	if agstrFurikaebi = "" then
		agstrFurikaebi = cfFormatDate(Request("Taisho_Year"),Request("Taisho_Month"),Request("Taisho_Day"))
	end if
	aglngGyoshokuCd	= Request("hidGyoshokuCd")		'業者食材コード
	if Request("selKamoku")<>"0" then
		apKamokuNm  = Request("hidKamokuNM")
	end if

	aglngSakiChikuCd= Request("selSakiChiku")		'振替先地区CD
	aglngSakiGyotaiCd= Request("selSakiGyotai")		'振替先業態CD
	aglngSakiTenpoCd= Request("selSakiTenpo")		'振替先店舗CD
	aglngSakiBumonCd= Request("selSakiBumon")		'振替先部門CD

'# Rev 13.11.01 配送ﾊﾟﾀｰﾝ追加 by minenaga
	aglngHaisoPattern = Clng(Request("selHaisoPattern"))    ''基本配送のとき0が入る

    call afGetFurikaeTankaHyoujiSeigyoFlg

	call afGetShokuzai
	
end sub
%>

<%
sub afGetShokuzai()
'************************************************************************
'*  関数名　　: sub afGetShokuzai() 
'*  版数　　　: 001
'*  機能概要　: 検索条件の業者企業食材データ取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2006/02/15 Ver 001 版数を001とする  toho大森
'*            : 2010/06/04 Rev 10.6.4 単価設定機能追加対応:ﾛｸﾞ出力機能追加 by宮本
'************************************************************************
Dim xSql

    '振替元店舗区分の取得
    xSql = "SELECT M_店舗.店舗区分"
    xSql = xSql & " FROM M_店舗"
    xSql = xSql & " WHERE M_店舗.企業CD = " & aglngKigyoCd
    xSql = xSql & " AND M_店舗.店舗CD = " & aglngMotoTenpoCd
	select case cfMkArraySearchData(xSql,agintDataCnt3,agstrDataTbl3,True)
	case SQL_NG
	'エラー
		Call csOutputLogTxt(err.number, "afGetShokuzai(shokuzaidata.asp):" & err.Description & "【SQL】" & xSql, "Error", "tgf310")
		agstrMsg = "処理がタイムアウトになりました。<br>時間をおいて再度実行してください。"
		call asNullHTML
	case SQL_DATA_NONE
	'検索データ無し
		agstrMsg = "指定した食材が削除されています"
		call asNullHTML
	end select

    If Cint(aglngKamokuCd) = 0 Then
	    '科目コード取得
	    If afGetKamokuCd = false Then Exit Sub
	End If

    '振替食材の諸情報取得
	xSql = "SELECT "
	xSql = xSql & "WK_食材.企業食材CD,WK_食材.企業食材名称, "
	xSql = xSql & "ISNULL(振替日,''),SUM(ISNULL(振替数量,0)) AS 振替数量合計,SUM(ISNULL(振替金額,0)) AS 振替金額合計 "
	xSql = xSql & "FROM "
	xSql = xSql & "      M_企業食材 AS WK_食材 "
	'xSql = xSql & " (SELECT VM_企業店舗食材.企業CD,企業食材CD,企業食材名称,科目CD FROM VM_企業店舗食材 "
	'xSql = xSql & "    INNER JOIN M_大分類 "
	'xSql = xSql & "    ON  VM_企業店舗食材.企業CD = M_大分類.企業CD "
	'xSql = xSql & "    AND VM_企業店舗食材.大分類CD = M_大分類.大分類CD "
	'xSql = xSql & "  WHERE VM_企業店舗食材.企業CD=" & aglngKigyoCd & " "
	'xSql = xSql & "  AND   店舗CD=" & aglngMotoTenpoCd & " "
	'xSql = xSql & "  AND   企業食材CD='" & aglngShokuzaiCd & "') AS WK_食材 "
	xSql = xSql & "LEFT JOIN "

    '--------------------------------------------振替ファイルをJOIN
	xSql = xSql & " (SELECT G_振替F.企業CD,振替元店舗CD,振替元部門CD,振替先店舗CD,振替先部門CD, "
	xSql = xSql & "  振替日,企業食材CD,振替数量,振替金額,科目CD "
	xSql = xSql & "  FROM G_振替F "

	xSql = xSql & "  LEFT JOIN M_店舗 "
	xSql = xSql & "   ON  G_振替F.企業CD = M_店舗.企業CD "
	xSql = xSql & "   AND G_振替F.振替先店舗CD = M_店舗.店舗CD "

	xSql = xSql & "  WHERE G_振替F.企業CD=" & aglngKigyoCd & " "
	xSql = xSql & "  AND   振替元店舗CD=" & aglngMotoTenpoCd & " "
	xSql = xSql & "  AND   振替元部門CD=" & aglngMotoBumonCd & " "
	'地区・業態・店舗・部門選択指定時(0以外)は条件に付加
	if left(aglngSakiChikuCd,1) <> "N" and aglngSakiChikuCd <> "" and ISNULL(aglngSakiChikuCd) = false then
		xSql = xSql & "AND M_店舗.地区CD IN (" & aglngSakiChikuCd & ") "
	end if
	if left(aglngSakiGyotaiCd,1) <> "N" and aglngSakiGyotaiCd <> "" and ISNULL(aglngSakiGyotaiCd) = false then
		xSql = xSql & "AND M_店舗.業態CD IN (" & aglngSakiGyotaiCd & ") "
	end if
	if left(aglngSakiTenpoCd,1) <> "N" and aglngSakiTenpoCd <> "" and ISNULL(aglngSakiTenpoCd) = false then
		xSql = xSql & "AND 振替先店舗CD IN (" & aglngSakiTenpoCd & ") "
	end if
	if left(aglngSakiBumonCd,1) <> "N" and aglngSakiBumonCd <> "" and ISNULL(aglngSakiBumonCd) = false then
		xSql = xSql & "AND 振替先部門CD IN (" & aglngSakiBumonCd & ") "
	end if
	
	xSql = xSql & "  AND   振替日='" & agstrFurikaebi & "' "
	
	'Rev 13.11.01 配送ﾊﾟﾀｰﾝ追加
	If aglngHaisoPattern = 0 Then
	xSql = xSql & "  AND   ISNULL(配送ﾊﾟﾀｰﾝCD,0) = 0"
	Else
	xSql = xSql & "  AND   配送ﾊﾟﾀｰﾝCD=" & aglngHaisoPattern
	End If

	if aglngKamokuCd = "0" then
		xSql = xSql & "  AND G_振替F.科目CD=WK_食材.科目CD "
	else
		xSql = xSql & "  AND 科目CD=" & aglngKamokuCd & " "
	end if
	
	xSql = xSql & "  AND   企業食材CD='" & aglngShokuzaiCd & "') AS G_振替F "
    '--------------------------------------------振替ファイルをJOIN

	xSql = xSql & " ON WK_食材.企業CD=G_振替F.企業CD "
	xSql = xSql & "AND WK_食材.企業食材CD=G_振替F.企業食材CD "

    xSql = xSql & " WHERE "
    xSql = xSql & "       WK_食材.企業CD = " & aglngKigyoCd & " "
    xSql = xSql & "   AND WK_食材.企業食材CD = '" & aglngShokuzaiCd & "'"

	xSql = xSql & " GROUP BY WK_食材.企業食材CD,WK_食材.企業食材名称,振替日 "

	select case cfMkArraySearchData(xSql,agintDataCnt,agstrDataTbl,True)
	case SQL_NG
	'エラー
		Call csOutputLogTxt(err.number, "afGetShokuzai(shokuzaidata.asp):" & err.Description & "【SQL】" & xSql, "Error", "tgf310")
		agstrMsg = "処理がタイムアウトになりました。<br>時間をおいて再度実行してください。"
		call asNullHTML
	case SQL_DATA_NONE
	'検索データ無し
		agstrMsg = "指定した食材が削除されています"
		call asNullHTML
	case SQL_SUCCESS
	'検索データあり
		xSql = "SELECT COUNT(*) "

		xSql = xSql & "FROM "
		xSql = xSql & " (SELECT "
		xSql = xSql & "         M_店舗.地区CD "
		xSql = xSql & "        ,M_店舗.業態CD "
		xSql = xSql & "        ,G_振替F.振替先店舗CD "
		xSql = xSql & "        ,G_振替F.振替先部門CD "
		xSql = xSql & "    FROM G_振替F "

		xSql = xSql & "  LEFT JOIN M_店舗 "
		xSql = xSql & "   ON  G_振替F.企業CD = M_店舗.企業CD "
		xSql = xSql & "   AND G_振替F.振替先店舗CD = M_店舗.店舗CD "

		xSql = xSql & "  WHERE G_振替F.企業CD=" & aglngKigyoCd & " "
		xSql = xSql & "  AND   振替元店舗CD=" & aglngMotoTenpoCd & " "
		xSql = xSql & "  AND   振替元部門CD=" & aglngMotoBumonCd & " "
		'地区・業態・店舗・部門選択指定時(0以外)は条件に付加
		if left(aglngSakiChikuCd,1) <> "N" and aglngSakiChikuCd <> "" and ISNULL(aglngSakiChikuCd) = false then
			xSql = xSql & "AND M_店舗.地区CD IN (" & aglngSakiChikuCd & ") "
		end if
		if left(aglngSakiGyotaiCd,1) <> "N" and aglngSakiGyotaiCd <> "" and ISNULL(aglngSakiGyotaiCd) = false then
			xSql = xSql & "AND M_店舗.業態CD IN (" & aglngSakiGyotaiCd & ") "
		end if
		if left(aglngSakiTenpoCd,1) <> "N" and aglngSakiTenpoCd <> "" and ISNULL(aglngSakiTenpoCd) = false then
			xSql = xSql & "AND 振替先店舗CD IN (" & aglngSakiTenpoCd & ") "
		end if
		if left(aglngSakiBumonCd,1) <> "N" and aglngSakiBumonCd <> "" and ISNULL(aglngSakiBumonCd) = false then
			xSql = xSql & "AND 振替先部門CD IN (" & aglngSakiBumonCd & ") "
		end if
		xSql = xSql & "  AND   振替日='" & agstrFurikaebi & "' "
		xSql = xSql & "  AND   振替数量<>0 "
		
		'Rev 13.11.01 配送ﾊﾟﾀｰﾝ追加
		If aglngHaisoPattern = 0 Then
	    xSql = xSql & "  AND   ISNULL(配送ﾊﾟﾀｰﾝCD,0) = 0"
	    Else
	    xSql = xSql & "  AND   配送ﾊﾟﾀｰﾝCD=" & aglngHaisoPattern
	    End If

	    'if aglngKamokuCd = "0" then
	    '	xSql = xSql & "  AND G_振替F.科目CD=WK_食材.科目CD "
	    'else
		    xSql = xSql & "  AND 科目CD=" & aglngKamokuCd & " "
	    'end if
		
		xSql = xSql & "  AND   企業食材CD='" & aglngShokuzaiCd & "'  "
		xSql = xSql & "  GROUP BY "
		xSql = xSql & "          地区CD,"
		xSql = xSql & "          業態CD,"
		xSql = xSql & "          振替先店舗CD,"
		xSql = xSql & "          振替先部門CD"
		xSql = xSql & "  ) AS G_振替F "
'		xSql = xSql & "  AND   企業食材CD='" & aglngShokuzaiCd & "') AS G_振替F "
		'xSql = xSql & "LEFT JOIN "
		'xSql = xSql & " (SELECT VM_企業店舗食材.企業CD,企業食材CD,企業食材名称,科目CD FROM VM_企業店舗食材 "
		'xSql = xSql & "    INNER JOIN M_大分類 "
		'xSql = xSql & "    ON  VM_企業店舗食材.企業CD = M_大分類.企業CD "
		'xSql = xSql & "    AND VM_企業店舗食材.大分類CD = M_大分類.大分類CD "
		'xSql = xSql & "  WHERE VM_企業店舗食材.企業CD=" & aglngKigyoCd & " "
		'xSql = xSql & "  AND   店舗CD=" & aglngMotoTenpoCd & " "
		'xSql = xSql & "  AND   企業食材CD='" & aglngShokuzaiCd & "') AS WK_食材 "
		'xSql = xSql & "ON WK_食材.企業CD=G_振替F.企業CD "
	
		select case cfMkArraySearchData(xSql,agintDataCnt2,agstrDataTbl2,True)
		case SQL_NG
		'エラー
			Call csOutputLogTxt(err.number, "afGetShokuzai(shokuzaidata.asp):" & err.Description & "【SQL】" & xSql, "Error", "tgf310")
			agstrMsg = "処理がタイムアウトになりました。<br>時間をおいて再度実行してください。"
			call asNullHTML
		case SQL_DATA_NONE
		'検索データ無し
			agstrMsg = "指定した食材が削除されています"
			call asNullHTML
		case SQL_SUCCESS
		'検索データあり
			call asEditHTML
		end select
	end select

End sub
%>

<%
Sub asEditHTML()
'************************************************************************
'*  関数名　　: Sub asEditHTML() 
'*  版数　　　: 001
'*  機能概要　: 明細表示HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2006/02/15 Ver 001 版数を001とする  toho大森
'************************************************************************
%>
<body onLoad="frmShokuzai.submit();">
	
	<table align="center" height="100%" width="100%">
	<tr><td>
        
  <% if aglngFurikaeTankaHyoujiSeigyoFlg = 0 then %>
	<form action="meisai_SeigyoFlag_Off.asp" method="POST" name="frmShokuzai" target="fraMeisai" onsubmit="return false">
  <% else %>
    <form action="meisai_SeigyoFlag_On.asp" method="POST" name="frmShokuzai" target="fraMeisai" onsubmit="return false">
  <% end if %>
	<!--見出し・明細部-->
	<table ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="1" width="700px" bordercolor="<% = GG_TABLE_BORDERCOLOR %>" bordercolordark="<% = GG_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = GG_TABLE_BORDERCOLORLIGHT %>">
		<tr bgcolor="<% = GG_TABLE_TITLE %>" height="15px">
			<td width="15%" NOWRAP align="center">
				<font color="white">食材ｺｰﾄﾞ</font></td>
			<td width="45%" NOWRAP align="center">
				<font color="white">食材名称</font></td>
			<td width="10%" NOWRAP align="center">
				<font color="white">振替日</font></td>
			<td width="10%" NOWRAP align="center">
				<font color="white">振替数量合計</font></td>
			<td width="10%" NOWRAP align="center">
				<font color="white">振替金額合計</font></td>
			<td width="10%" NOWRAP align="center">
				<font color="white">振替先店舗数</font></td></tr>

		<tr height="20px" bgcolor="<% = GG_TABLE_FIELD %>">
			<!--食材CD-->
			<td align="right" NOWRAP><%=aglngShokuzaiCd %></td>			
			<!--食材名称-->
			<td align="left" NOWRAP><%=agstrShokuzaiNm %></td>			
			<!--振替日-->
			<td align="left" NOWRAP><%=agstrFurikaebi %></td>			
			<!--振替数量合計-->
			<td align="right" NOWRAP id="idSukei"><%=FormatNumber(agstrDataTbl(3,0),3,-1,0,-1) %></td>			
			<!--振替金額合計-->
			<td align="right" NOWRAP id="idKinkei"><%=FormatNumber(agstrDataTbl(4,0),0,-1,0,-1) %></td>
			<!--振替先店舗数-->
			<td align="right" NOWRAP id="idTenkei"><%=FormatNumber(agstrDataTbl2(0,0),0,-1,0,-1) %></td></tr>
	</table>
    <input type="hidden" name="hidSessionID" value="<%=agstrSessionID%>">		<!--ｾｯｼｮﾝID-->
    <input type="hidden" name="hidSysDate" value="<%= agstrSysDate %>">			<!--作成日付-->

	<input type="hidden" name="hidShiireCd" value="<%=aglngShiireCd%>">				<!--仕入先CD-->
	<input type="hidden" name="hidShokuzaiCd" value="<%=aglngShokuzaiCd%>">			<!--食材CD-->
	<input type="hidden" name="hidFurikaebi" value="<%=agstrFurikaebi%>">			<!--振替日-->
	<input type="hidden" name="hidGyoshokuCd" value="<%=aglngGyoshokuCd%>">			<!--食材CD-->
	<input type="hidden" name="selKamoku" value="<%=Request("selKamoku")%>">		<!--科目CD-->
	<input type="hidden" name="selKensu" value="<%=Request("selKensu")%>">			<!--表示件数-->
	<input type="hidden" name="selMotoTenpo" value="<%=aglngMotoTenpoCd%>">			<!--振替元店舗-->
	<input type="hidden" name="hidMotoTenKbn" value="<%=agstrDataTbl3(0,0)%>">		<!--振替元店舗区分-->
	<input type="hidden" name="selMotoBumon" value="<%=aglngMotoBumonCd%>">			<!--振替元部門-->
	<input type="hidden" name="selSakiChiku" value="<%=Request("selSakiChiku")%>">	<!--振替先店舗-->
	<input type="hidden" name="selSakiGyotai" value="<%=Request("selSakiGyotai")%>"><!--振替先店舗-->
	<input type="hidden" name="selSakiTenpo" value="<%=Request("selSakiTenpo")%>">	<!--振替先店舗-->
	<input type="hidden" name="selSakiBumon" value="<%=Request("selSakiBumon")%>">	<!--振替先部門-->
	<input type="hidden" name="radSort" value="<%=Request("radSort")%>">			<!--表示順-->
	<input type="hidden" name="hidPageHoukou" value="0">							<!--頁方向-->
	<input type="hidden" name="hidRecNum" value="0">
	<% 'Rev 13.11.01 配送ﾊﾟﾀｰﾝ追加 %>
	<input type="hidden" name="hidHaisoPattern" value="<%=aglngHaisoPattern%>">     <!--配送ﾊﾟﾀｰﾝCD-->
	
	</form>
	
	</td>
	</tr>
	</table>
	

	</body>
	</html>
<%
end sub
%>

<%
Sub asNullHTML()
'************************************************************************
'*  関数名　　: Sub asNullHTML() 
'*  版数　　　: 001
'*  機能概要　: NULLHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2006/02/15 Ver 001 版数を001とする  toho大森
'************************************************************************

'HTML作成
%>
<body onLoad="frmShokuzai.submit();">
  <% if aglngFurikaeTankaHyoujiSeigyoFlg = 0 then %>
	<form action="meisai_SeigyoFlag_Off.asp" method="POST" name="frmShokuzai" target="fraMeisai" onsubmit="return false">
  <% else %>
    <form action="meisai_SeigyoFlag_On.asp" method="POST" name="frmShokuzai" target="fraMeisai" onsubmit="return false">
  <% end if %>
		<input type="hidden" name="hidMsg" value="<%=agstrMsg%>">	<!--ｴﾗｰﾒｯｾｰｼﾞ-->	    
		<input type="hidden" name="selKensu" value="<%=Request("selKensu")%>">			<!--表示件数-->
	</form>
</body>
</html>
<%
end sub
%>


<%
Function afGetKamokuCd()
'************************************************************************
'*  関数名　　: Function afGetKamokuCd()
'*  版数　　　: 001
'*  機能概要　: 科目CD取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2014/02/22 Ver 001 版数を001とする  江崎
'************************************************************************
Dim xSql
    
    afGetKamokuCd = False

    aglngKamokuCd = 0

    xSql = xSql & " SELECT M_科目.科目CD "
    xSql = xSql & " FROM M_企業食材 "
    xSql = xSql & " INNER JOIN M_大分類 "
    xSql = xSql & " ON M_企業食材.企業CD = M_大分類.企業CD "
    xSql = xSql & " AND M_企業食材.大分類CD = M_大分類.大分類CD "
    xSql = xSql & " "
    xSql = xSql & " LEFT JOIN  M_科目変換設定 M_科目変換設定_優先順1 "
    xSql = xSql & "  ON  M_企業食材.企業CD             = M_科目変換設定_優先順1.企業CD "
    xSql = xSql & " AND  M_科目変換設定_優先順1.店舗CD = " & aglngMotoTenpoCd
    xSql = xSql & " AND  M_科目変換設定_優先順1.部門CD = 0"
    xSql = xSql & " AND  M_企業食材.大分類CD           = M_科目変換設定_優先順1.大分類CD "
    xSql = xSql & " AND  M_企業食材.中分類CD           = M_科目変換設定_優先順1.中分類CD "
    xSql = xSql & " LEFT JOIN  M_科目変換設定 M_科目変換設定_優先順2  "
    xSql = xSql & " "
    xSql = xSql & "  ON  M_企業食材.企業CD             = M_科目変換設定_優先順2.企業CD "
    xSql = xSql & " AND  M_科目変換設定_優先順2.店舗CD = " & aglngMotoTenpoCd
    xSql = xSql & " AND  M_科目変換設定_優先順2.部門CD = 0"
    xSql = xSql & " AND  M_企業食材.大分類CD           = M_科目変換設定_優先順2.大分類CD "
    xSql = xSql & " AND  M_科目変換設定_優先順2.中分類CD = 0 "
    xSql = xSql & " LEFT JOIN  M_科目変換設定 M_科目変換設定_優先順3 "
    xSql = xSql & "  ON  M_企業食材.企業CD             =  M_科目変換設定_優先順3.企業CD "
    xSql = xSql & " "
    xSql = xSql & " AND  M_科目変換設定_優先順3.店舗CD = 0  "
    xSql = xSql & " AND  M_科目変換設定_優先順3.部門CD = 0"
    xSql = xSql & " AND  M_企業食材.大分類CD           = M_科目変換設定_優先順3.大分類CD "
    xSql = xSql & " AND  M_企業食材.中分類CD           = M_科目変換設定_優先順3.中分類CD "
    xSql = xSql & " "
    xSql = xSql & " LEFT JOIN  M_科目変換設定 M_科目変換設定_優先順4 "
    xSql = xSql & "  ON  M_企業食材.企業CD             = M_科目変換設定_優先順4.企業CD "
    xSql = xSql & " AND  M_科目変換設定_優先順4.店舗CD = 0 "
    xSql = xSql & " AND  M_科目変換設定_優先順4.部門CD = 0"
    xSql = xSql & " AND  M_企業食材.大分類CD           = M_科目変換設定_優先順4.大分類CD "
    xSql = xSql & " AND  M_科目変換設定_優先順4.中分類CD = 0 "
    xSql = xSql & " "
    xSql = xSql & " LEFT JOIN "
    xSql = xSql & "   M_科目 "
    xSql = xSql & "    ON M_大分類.企業CD = M_科目.企業CD "
    xSql = xSql & "   AND  ISNULL(M_科目変換設定_優先順1.変換後科目CD "
    xSql = xSql & "   ,      ISNULL(M_科目変換設定_優先順2.変換後科目CD "
    xSql = xSql & "   ,        ISNULL(M_科目変換設定_優先順3.変換後科目CD "
    xSql = xSql & "   ,          ISNULL(M_科目変換設定_優先順4.変換後科目CD "
    xSql = xSql & "   ,            ISNULL(M_大分類.科目CD, 0)"
    xSql = xSql & "              ) "
    xSql = xSql & "            ) "
    xSql = xSql & "          ) "
    xSql = xSql & "        ) = M_科目.科目CD "
    xSql = xSql & " WHERE M_大分類.企業CD=" & aglngKigyoCd
    xSql = xSql & "   AND M_科目.企業CD=" & aglngKigyoCd
    xSql = xSql & "   AND M_企業食材.企業食材CD='" & aglngShokuzaiCd & "'"

    select case cfGetSearchData(xSql, aglngKamokuCd, True)
    case SQL_NG
    'エラー
	    Call csOutputLogTxt(err.number, "afGetKamokuCd(shokuzaidata.asp):" & err.Description & "【SQL】" & xSql, "Error", "tgf310")
	    agstrMsg = "処理がタイムアウトになりました。<br>時間をおいて再度実行してください。"
	    call asNullHTML
	    Exit Function
    end select

    afGetKamokuCd = True

End Function
%>

<%
function afGetFurikaeTankaHyoujiSeigyoFlg()
'************************************************************************
'*  関数名　　: function afGetFurikaeTankaHyoujiSeigyoFlg()
'*  版数　　　: 001
'*  機能概要　: M_在庫ｺﾝﾄﾛｰﾙ.振替機能本部単価表示制御ﾌﾗｸﾞの取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: Rev 22.4.18 新規作成 by 横尾
'************************************************************************
	Dim apstrSQL                'SQL文
	Dim apintKensu				'件数
	Dim apstrData()				'決算ﾃﾞｰﾀ

    
    apstrSQL = "SELECT 振替機能本部単価表示制御ﾌﾗｸﾞ FROM M_在庫ｺﾝﾄﾛｰﾙ WITH (NOLOCK) WHERE 企業CD=" & Session("Wk_ComCD")

    select case cfMkArraySearchData(apstrSQL,apintKensu,apstrData,True)

    case SQL_SUCCESS
    	aglngFurikaeTankaHyoujiSeigyoFlg = Cint(apstrData(0,0))
    case SQL_DATA_NONE     
        exit function
    case SQL_NG
		Call csOutputLogTxt(err.number, "afGetFurikaeTankaHyoujiSeigyoFlg(shokuzai.asp):" & err.Description & "【SQL】" & apstrSQL, "Error", "tgf310")
        exit function
    end select


end function
%>
