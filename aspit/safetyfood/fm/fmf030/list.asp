<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*  ファイル名  : list.asp
'*  機能概要    : 検索画面を表示
'*  備考        :
'*  更新履歴    : 2008/12/15 Rev 8.12.15 新規作成  by 北原
'*              : 2010/10/14 Rev 10.10.14 企業での食材関連付ﾏｽﾀ遷移時処理追加　by 神田
'*              : 2014/06/27 Rev 14.6.24 食の安心情報参照  by 樋野
'*              : Rev 22.1.11  No.266 ASPIT食の安心・FC・その他機能のマルチブラウザ対応（優先度：低）（s-1138） by 吉村
'************************************************************************

'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common/include.asp"-->
<!--#INCLUDE FILE="../../../food/common/putlog.asp"-->

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="../../common/ss_fm.css">
</head>

<%
Dim aplngGyosyaCd           '引継業者ｺｰド
Dim aglngShokuzaiCd         '引継業者食材ｺｰド(※企業ﾛｸﾞｲﾝ食材関連付ﾏｽﾀ遷移時は企業食材ｺｰﾄﾞ)
Dim agstrShokuzaiNm         '引継業者食材名称(※企業ﾛｸﾞｲﾝ食材関連付ﾏｽﾀ遷移時は企業食材名称)
Dim aplngKigyoCd            '引継選択企業ｺｰド
Dim aplngGShokuCd			'引継業者食材ｺｰﾄﾞ(※企業ﾛｸﾞｲﾝ食材関連付ﾏｽﾀ遷移時のみ使用)
Dim apintTransFlg           '遷移ﾌﾗｸﾞ(食材関連付ﾏｽﾀから遷移時:0 
									 '業者企業食材ﾏｽﾀより遷移時:1 
									 '企業ﾛｸﾞｲﾝ食材関連付ﾏｽﾀから遷移時:2)
Dim apintDisplyFlg          '表示ﾌﾗｸﾞ(1;更新ﾓｰﾄﾞ 2;閲覧ﾓｰﾄﾞ)
    
Dim aglngShokuzaiCnt		'検索データ数
Dim agstrShokuzaiData()		'検索結果データ
Dim agstrDataColor()        'データ行背景色格納
    
Const COL_SYOKUZAICD     = 0
Const COL_SYOKUZAINM     = 1
Const COL_KIGYOCD        = 2
Const COL_KIGYONM        = 3
Const COL_FDBNM          = 4
Const COL_SORT           = 5
Const COL_MAKERCD        = 6
Const COL_MAKERPRICD     = 7
Const COL_COMITEMCD      = 8
Const COL_KIGYOSELECT    = 9
Const COL_FDBFLG         = 10
Const COL_KIGYO_ITFCD    = 11
Const COL_ZENKIGYO_ITFCD = 12

    call Main
 
Sub Main()
			
	'DB接続
	if Not cfConnectDatabase then 
		call csOutputLogTxt(err.number, "DB接続ｴﾗｰ(list.asp)" & err.Description, "Error","fmf030")
		exit sub
	end if
	
    '遷移ﾌﾗｸﾞ
    apintTransFlg = Request("hidTransFlg")
    
	If apintTransFlg = 2 Then
		'引継企業食材CD　
		aglngShokuzaiCd = Request("hidKigyoShokuCd")
		'引継企業食材名称
		agstrShokuzaiNm = Request("hidKigyoShokuNm")
		'引継業者CD
		aplngGyosyaCd = Split(Request("hidGyosyaCd"),",")
		'引継業者食材CD
		aplngGShokuCd = Split(Request("hidShokuzaiCd"),",")
	Else
		'引継業者CD
		aplngGyosyaCd=Request("hidGyosyaCd")
		'引継業者食材CD　
		aglngShokuzaiCd=Request("hidShokuzaiCd")
		'引継業者食材名称
		agstrShokuzaiNm=Request("hidShokuzaiNm")
	End If
	
    if apintTransFlg = "0" then
    '引継企業CD
	aplngKigyoCd=Split(Request("hidSelectKigyoCd"),",")
	else
	'引継企業CD
	aplngKigyoCd=Request("hidSelectKigyoCd")
	end if
    '表示ﾌﾗｸﾞ
    apintDisplyFlg=2
    
    '++++ 画面表示選択 ++++
    Select Case apintTransFlg
    
    '**** 企業ﾛｸﾞｲﾝ食材関連付ﾏｽﾀ遷移時 ****
    Case 2
		Call asEditKigyoKanrenHTML
    
    '**** 業者ﾛｸﾞｲﾝ食材関連付ﾏｽﾀ遷移時
	'		Or 業者企業食材ﾏｽﾀ遷移時 ****
    Case Else
		'選択結果表示
		call asEditHtml
	
	End Select
	
	'javascript書出
	call asJavascript()
	
	'DB接続解除
	call cfCloseDatabase
	
end sub

%>

<%
Sub asEditHtml()
'************************************************************************
'*  関数名      : Sub asEditHtml()
'*  機能概要    : HTML作成
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : 2008/12/15 Rev 8.12.15 新規作成  by 北原
'*              : 2009/10/30 Rev 9.10.30 取得条件変更  by Seike
'*              : 2012/02/10 Rev 12.2.10  関連有無の条件にASPIT使用期間を追加 by 酒匂
'*              : Rev 22.1.11  No.266 ASPIT食の安心・FC・その他機能のマルチブラウザ対応（優先度：低）（s-1138） by 吉村
'************************************************************************
Dim xIdx			'ｲﾝﾃﾞｯｸｽ
Dim xIdxSelect    	'ｲﾝﾃﾞｯｸｽ
Dim titleKey        'FDB名称

	'SQL文作成
	xStr = "SELECT M_業者企業食材.業者食材CD,"
	xStr = xStr & "M_業者企業食材.業者食材名称, "
	xStr = xStr & "M_業者企業食材.企業CD, "
	xStr = xStr & "M_企業.企業略称, "
	xStr = xStr & "ISNULL(ISNULL(M_FDB商品情報_商品基本他.商品名・長, FDB商品情報.商品名・長),'未設定') AS FDB商品名称, "
	xStr = xStr & "CASE WHEN M_FDB商品情報_商品基本他.商品名・長 IS NULL AND FDB商品情報.商品名・長 IS NULL THEN 1 "
	xStr = xStr & "ELSE 0 END AS 並び順, "
	xStr = xStr & "ISNULL(ISNULL(M_FDB商品情報_商品基本他.メーカーコード, FDB商品情報.メーカーコード),''), "
	xStr = xStr & "ISNULL(ISNULL(M_FDB商品情報_商品基本他.メーカープライベートコード, FDB商品情報.メーカープライベートコード),''), "
	xStr = xStr & "ISNULL(ISNULL(M_FDB商品情報_商品基本他.共通商品コード, FDB商品情報.共通商品コード),''), "
	xStr = xStr & "CASE WHEN M_FDB商品情報_商品基本他.業者CD IS NOT NULL THEN 1 "
	xStr = xStr & "		WHEN FDB商品情報.業者CD IS NOT NULL THEN 0 "
	xStr = xStr & "ELSE 2 END AS 企業選択ﾌﾗｸﾞ, "
	xStr = xStr & "ISNULL(ISNULL(M_FDB商品関連.FDBFLG,全企業FDB商品関連.FDBFLG),9), "
	xStr = xStr & "ISNULL(M_FDB商品関連.ITFコード,0), "
	xStr = xStr & "ISNULL(全企業FDB商品関連.ITFコード,0) "
	xStr = xStr & "FROM M_業者企業食材 "
	xStr = xStr & "INNER JOIN M_企業選択 ON "
	xStr = xStr & "M_業者企業食材.業者CD=M_企業選択.仕入先CD AND "
	xStr = xStr & "M_業者企業食材.企業CD=M_企業選択.企業CD "
	'xStr = xStr & "LEFT JOIN M_FDB商品関連 ON "
	xStr = xStr & "LEFT JOIN ("
	xStr = xStr & "SELECT M_FDB商品関連.* "
	xStr = xStr & "FROM M_FDB商品情報_商品基本他 INNER JOIN M_FDB商品関連 "
	xStr = xStr & "ON (M_FDB商品情報_商品基本他.メーカーコード = M_FDB商品関連.メーカーコード "
	xStr = xStr & "AND M_FDB商品情報_商品基本他.メーカープライベートコード = M_FDB商品関連.メーカープライベートコード "
	xStr = xStr & "AND M_FDB商品情報_商品基本他.共通商品コード = M_FDB商品関連.共通商品コード  "
	xStr = xStr & "AND M_FDB商品情報_商品基本他.業者CD = (SELECT CASE WHEN M_FDB商品関連.FDBFLG = 1 THEN 0 ELSE M_FDB商品関連.業者CD END )) "	
	xStr = xStr & "LEFT JOIN M_FDBASPIT使用期間 "
	xStr = xStr & "ON (M_FDB商品情報_商品基本他.メーカーコード = M_FDBASPIT使用期間.メーカーコード "
	xStr = xStr & "AND M_FDB商品情報_商品基本他.メーカープライベートコード = M_FDBASPIT使用期間.メーカープライベートコード "
	xStr = xStr & "AND M_FDB商品情報_商品基本他.共通商品コード = M_FDBASPIT使用期間.共通商品コード "
	xStr = xStr & "AND M_FDB商品情報_商品基本他.業者CD = M_FDBASPIT使用期間.業者CD) "
	xStr = xStr & "WHERE ISNULL(M_FDBASPIT使用期間.ASPIT使用開始日,'0000/00/00') <= '" & format(Now, "yyyy/mm/dd") & "' "
	xStr = xStr & "AND ISNULL(M_FDBASPIT使用期間.ASPIT使用終了日,'9999/99/99') >= '" & format(DateAdd("yyyy",-1,now()), "yyyy/mm/dd") & "' "
	xStr = xStr & ") M_FDB商品関連 ON "	
	xStr = xStr & "M_業者企業食材.業者食材CD=M_FDB商品関連.業者食材CD AND "	
	xStr = xStr & "M_業者企業食材.業者CD=M_FDB商品関連.業者CD AND "	
	xStr = xStr & "M_業者企業食材.企業CD=M_FDB商品関連.企業CD "
	'xStr = xStr & "LEFT JOIN M_FDB商品関連 全企業FDB商品関連 ON "
	xStr = xStr & "LEFT JOIN ("
	xStr = xStr & "SELECT M_FDB商品関連.* "
	xStr = xStr & "FROM M_FDB商品情報_商品基本他 INNER JOIN M_FDB商品関連 "
	xStr = xStr & "ON (M_FDB商品情報_商品基本他.メーカーコード = M_FDB商品関連.メーカーコード "
	xStr = xStr & "AND M_FDB商品情報_商品基本他.メーカープライベートコード = M_FDB商品関連.メーカープライベートコード "
	xStr = xStr & "AND M_FDB商品情報_商品基本他.共通商品コード = M_FDB商品関連.共通商品コード "
	xStr = xStr & "AND M_FDB商品情報_商品基本他.業者CD = (SELECT CASE WHEN M_FDB商品関連.FDBFLG = 1 THEN 0 ELSE M_FDB商品関連.業者CD END )) "	
	xStr = xStr & "LEFT JOIN M_FDBASPIT使用期間 "
	xStr = xStr & "ON (M_FDB商品情報_商品基本他.メーカーコード = M_FDBASPIT使用期間.メーカーコード "
	xStr = xStr & "AND M_FDB商品情報_商品基本他.メーカープライベートコード = M_FDBASPIT使用期間.メーカープライベートコード "
	xStr = xStr & "AND M_FDB商品情報_商品基本他.共通商品コード = M_FDBASPIT使用期間.共通商品コード "
	xStr = xStr & "AND M_FDB商品情報_商品基本他.業者CD = M_FDBASPIT使用期間.業者CD) "
	xStr = xStr & "WHERE ISNULL(M_FDBASPIT使用期間.ASPIT使用開始日,'0000/00/00') <= '" & format(Now, "yyyy/mm/dd") & "' "
	xStr = xStr & "AND ISNULL(M_FDBASPIT使用期間.ASPIT使用終了日,'9999/99/99') >= '" & format(DateAdd("yyyy",-1,now()), "yyyy/mm/dd") & "' "
	xStr = xStr & ") 全企業FDB商品関連 ON "
	xStr = xStr & "M_業者企業食材.業者食材CD=全企業FDB商品関連.業者食材CD AND "	
	xStr = xStr & "M_業者企業食材.業者CD=全企業FDB商品関連.業者CD AND "	
	xStr = xStr & "全企業FDB商品関連.企業CD=0 "	
	xStr = xStr & "LEFT JOIN M_企業 ON "
	xStr = xStr & "M_業者企業食材.企業CD=M_企業.企業CD "
	xStr = xStr & "LEFT JOIN M_FDB商品情報_商品基本他 ON "
	xStr = xStr & "M_FDB商品情報_商品基本他.業者CD= ( CASE WHEN M_FDB商品関連.FDBFLG=1 THEN 0 ELSE M_FDB商品関連.業者CD END ) AND "
	xStr = xStr & "M_FDB商品関連.メーカーコード=M_FDB商品情報_商品基本他.メーカーコード AND "
	xStr = xStr & "M_FDB商品関連.メーカープライベートコード=M_FDB商品情報_商品基本他.メーカープライベートコード AND "
	xStr = xStr & "M_FDB商品関連.共通商品コード=M_FDB商品情報_商品基本他.共通商品コード "
	xStr = xStr & "LEFT JOIN M_FDB商品情報_商品基本他 FDB商品情報 ON "
	xStr = xStr & "FDB商品情報.業者CD= ( CASE WHEN 全企業FDB商品関連.FDBFLG=1 THEN 0 ELSE 全企業FDB商品関連.業者CD END ) AND "
	xStr = xStr & "全企業FDB商品関連.メーカーコード=FDB商品情報.メーカーコード AND "
	xStr = xStr & "全企業FDB商品関連.メーカープライベートコード=FDB商品情報.メーカープライベートコード AND "
	xStr = xStr & "全企業FDB商品関連.共通商品コード=FDB商品情報.共通商品コード "	
	xStr = xStr & "LEFT JOIN M_企業修正 ON "
	xStr = xStr & "M_業者企業食材.企業CD=M_企業修正.企業CD "
	xStr = xStr & "WHERE (M_業者企業食材.業者CD = " & aplngGyosyaCd & " )"
	xStr = xStr & "AND   M_業者企業食材.業者食材CD = '" & aglngShokuzaiCd & "' "
    xStr = xStr & "AND   M_業者企業食材.業者食材名称 = '" & agstrShokuzaiNm & "' "
    xStr = xStr & "AND   M_業者企業食材.商品情報管理区分 = 0 "
   	xStr = xStr & "AND   M_企業修正.食の安心情報サービス使用区分 = 1 "	
    xStr = xStr & "ORDER BY 並び順 ,FDB商品名称 "
    
    '検索データの取得
	select case cfMkArraySearchData(xStr,aglngShokuzaiCnt,agstrShokuzaiData,false)
	case SQL_DATA_NONE,SQL_DATA_DEL
	'データ無し処理
		call asErrorHTML(SQL_DATA_NONE)
		exit sub
	case SQL_NG
	'Dbエラー時処理
		call csOutputLogTxt(err.number, "asEditHtml(list.asp):" & err.Description & "【SQL】" & xStr, "Error","fmf030")
		call asErrorHTML(SQL_NG)
		exit sub
	end select
	
	'データ行背景色格納
	redim agstrDataColor(aglngShokuzaiCnt-1)
	for xIdx = 0 to aglngShokuzaiCnt-1
	    
	    select case apintTransFlg
	    
	    '**食材関連付ﾏｽﾀから遷移**
	    case "0"
			'①全選択されている場合
			if aplngKigyoCd(0) = "0" then
				'**選択されていたら背景色ｾｯﾄ**
				for xIdxSelect = 0 to ubound(aplngKigyoCd,1)
					if cstr(agstrShokuzaiData(COL_KIGYOCD,xIdx))=cstr(aplngKigyoCd(xIdxSelect)) then
						agstrDataColor(xIdx)="tdSelect"
						exit for
					end if
				next
				'**企業毎にFDB関連付がされていなかったら背景色ｾｯﾄ**
				if agstrDataColor(xIdx)="" then
					if agstrShokuzaiData(COL_KIGYOSELECT,xIdx) = "0" or agstrShokuzaiData(COL_KIGYOSELECT,xIdx) = "2" then
						agstrDataColor(xIdx)="tdSelect"
					else
						agstrDataColor(xIdx)="tdData"
					end if
				end if
			else
			'②全選択されていない場合
			    '**選択されていたら背景色ｾｯﾄ**
				for xIdxSelect = 0 to ubound(aplngKigyoCd,1)
					if cstr(agstrShokuzaiData(COL_KIGYOCD,xIdx))=cstr(aplngKigyoCd(xIdxSelect)) then
						agstrDataColor(xIdx)="tdSelect"
						exit for
					end if
				next
				if agstrDataColor(xIdx)="" then
					agstrDataColor(xIdx)="tdData"
				end if
			end if
		
		'**業者企業食材ﾏｽﾀから遷移**
		case "1"
		    '①全選択されている場合
		    '**全ての項目に背景色ｾｯﾄ**
		    if aplngKigyoCd = "0" then
				if agstrShokuzaiData(COL_KIGYOSELECT,xIdx) = "0" or agstrShokuzaiData(COL_KIGYOSELECT,xIdx) = "2" then
					agstrDataColor(xIdx)="tdSelect"
				else
					agstrDataColor(xIdx)="tdData"
				end if
		    else
		    '②全選択されていない場合
		    '**一致する企業CDにのみ背景色ｾｯﾄ**
				if cstr(agstrShokuzaiData(COL_KIGYOCD,xIdx))=cstr(aplngKigyoCd) then
					agstrDataColor(xIdx)="tdSelect"
				else
					agstrDataColor(xIdx)="tdData"
				end if
			end if
		end select
	
	next

%>

<body onload="">
<form action="searchkanren..asp" method="POST" name="frmList" target="fraMeisai_k" onsubmit="return false">
	<table width="335px" class="tblTitle" align="center">

<!--タイトル-->
<!--業者食材情報-->
		<tr height="25px">
			<td nowrap align="center" class="tdCategory" colspan="2">業者食材情報</td>
		</tr>
		<tr height="25px">
			<td nowrap width="100px" align="left" class="tdCategory">業者食材コード</td>
			<%select case apintTransFlg%>
			<%case "0" %>
				<%if aplngKigyoCd(0) = "0" then%>
					<td nowrap class="tdSelect">
				<%else%>
					<td nowrap class="tdData">
				<%end if%>
			<%case "1"%>
				<%if aplngKigyoCd = "0" then%>
					<td nowrap class="tdSelect">
				<%else%>
					<td nowrap class="tdData">
				<%end if%>
			<%end select%>
					<%=aglngShokuzaiCd%>
			</td>
		</tr>
		<tr height="25px">
			<td nowrap align="left" class="tdCategory">業者食材名称</td>
			<%select case apintTransFlg%>
			<%case "0" %>
				<%if aplngKigyoCd(0) = "0" then%>
					<td class="tdSelect">
				<%else%>
					<td class="tdData">
				<%end if%>
			<%case "1"%>
				<%if aplngKigyoCd = "0" then%>
					<td class="tdSelect">
				<%else%>
					<td class="tdData">
				<%end if%>
			<%end select%>
				<%=agstrShokuzaiNm%>
			</td>
		</tr>
<!--現関連FDB商品情報-->
		<tr height="25px">
			<td nowrap align="center" class="tdCategory" colspan="2">現関連商品情報</td>
		</tr>			        
<!--データ-->
<%'件数分Loop%>
<%for xIdx = 0 to aglngShokuzaiCnt-1%>
        <%if agstrShokuzaiData(COL_FDBNM,xIdx)<>titleKey then%>
		<tr height="25px">
			<td nowrap width="100px" align="left" class="tdCategory">商品名称</td>
			<td class="tdData">
			<%if agstrShokuzaiData(COL_FDBNM,xIdx)="未設定" then%>
				<%=agstrShokuzaiData(COL_FDBNM,xIdx)%>
			<%else%>
				<%if cstr(agstrShokuzaiData(COL_KIGYOSELECT,xIdx)) = "1" then%>
			    <a href="javascript:asDetWindowOpen(<%=apintDisplyFlg%>,<%=agstrShokuzaiData(COL_FDBFLG,xIdx)%>,<%=aplngGyosyaCd%>,'<%=agstrShokuzaiData(COL_MAKERCD,xIdx)%>','<%=agstrShokuzaiData(COL_MAKERPRICD,xIdx)%>','<%=agstrShokuzaiData(COL_COMITEMCD,xIdx)%>','<%=agstrShokuzaiData(COL_KIGYO_ITFCD,xIdx)%>');"><%=agstrShokuzaiData(COL_FDBNM,xIdx)%></a>
			    <%else%>
			    <a href="javascript:asDetWindowOpen(<%=apintDisplyFlg%>,<%=agstrShokuzaiData(COL_FDBFLG,xIdx)%>,<%=aplngGyosyaCd%>,'<%=agstrShokuzaiData(COL_MAKERCD,xIdx)%>','<%=agstrShokuzaiData(COL_MAKERPRICD,xIdx)%>','<%=agstrShokuzaiData(COL_COMITEMCD,xIdx)%>','<%=agstrShokuzaiData(COL_ZENKIGYO_ITFCD,xIdx)%>');"><%=agstrShokuzaiData(COL_FDBNM,xIdx)%></a>
			    <%end if%>
			<%end if%>
			</td>
			<% titleKey=agstrShokuzaiData(COL_FDBNM,xIdx)%>
		</tr>
		<%end if%>
		<tr height="25px">
			<td nowrap align="left" colspan="2" class="<%=agstrDataColor(xIdx)%>"><%=agstrShokuzaiData(COL_KIGYONM,xIdx)%></td>
		</tr>
<%next%>
		
</form>
</td></tr></table>
</body>
</html>

<%
end sub
%>

<%
Sub asEditKigyoKanrenHTML()
'************************************************************************
'*  関数名      : Sub asMakeKigyoKanrenHTML()
'*  機能概要    : 企業ﾛｸﾞｲﾝ食材関連ﾏｽﾀ遷移時の画面表示
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴    : 2010/10/14 Ver 001 新規作成  by 神田
'*              : Rev 22.1.11  No.266 ASPIT食の安心・FC・その他機能のマルチブラウザ対応（優先度：低）（s-1138） by 吉村
'************************************************************************
'定数
Const CON_GYOSHACD = 0  '業者CD
Const CON_GYOSHANM = 1  '仕入先略称
Const CON_GSHOKUCD = 2  '業者食材CD
Const CON_GSHOKUNM = 3  '業者食材名称
Const CON_FDBNAME  = 4  'FDB商品名称
Const CON_ORDER	   = 5  '並び順
Const CON_MAKERCD  = 6  'ﾒｰｶｰｺｰﾄﾞ
Const CON_MAKERPCD = 7  'ﾒｰｶｰﾌﾟﾗｲﾍﾞｰﾄｺｰﾄﾞ
Const CON_KYOTUCD  = 8  '共通商品ｺｰﾄﾞ
Const CON_FDBFLG   = 9  'FDBFLG
Const CON_ITFCD    = 10 'ITFｺｰﾄﾞ
Const CON_SHOHINCD = 11 '企業商品ｺｰﾄﾞ【1:自社(企業)登録商品 / 0:自社登録商品でない】

Dim xIdx
Dim xWidth

	'表示ﾃﾞｰﾀを取得
	If afGetKigyoKanrenData = False Then Exit Sub


'****** HTML表記 ******
%>
<body onload="">
<form action="searchkanren..asp" method="POST" name="frmList" target="fraMeisai_k" onsubmit="return false">
<!--	<table width="335px" class="tblTitle" align="center">-->
	<%'ﾃｰﾌﾞﾙの横幅をｾｯﾄ
	If aglngShokuzaiCnt = 1 Then
		'業者食材が一件の場合
		xWidth = "335px"
	Else
		'業者食材が2件以上の場合
		xWidth = "310px"
	End If
	%>
	<table width="<%=xWidth%>" class="tblTitle" align="center">
	
	<!--企業食材情報-->
		<tr height="25px">
			<td nowrap align="center" class="tdCategory" colspan="2">
				企業食材情報
			</td>
		</tr>
		<tr height="25px">
			<td nowrap width="100px" align="left" class="tdCategory">
				企業食材コード
			</td>
			<td nowrap class="tdData">
				<%=aglngShokuzaiCd%>
			</td>
		</tr>
		<tr height="25px">
			<td nowrap align="left" class="tdCategory">
				企業食材名称
			</td>
			<td class="tdData">
				<%=agstrShokuzaiNm%>
			</td>
		</tr>
	<!--業者食材情報-->
	<%'件数分Loop%>
	<%For xIdx = 0 To aglngShokuzaiCnt-1%>
		<tr height="25px">
			<td nowrap align="center" class="tdCategory" colspan="2">
				業者食材情報
			</td>
		</tr>
		<tr height="25px">
			<td nowrap width="100px" align="left" class="tdCategory">
				仕入先名称
			</td>
			<td nowrap class="tdData">
				<%=agstrShokuzaiData(CON_GYOSHANM,xIdx)%>
			</td>
		</tr>
		<tr height="25px">
			<td nowrap width="100px" align="left" class="tdCategory">
				業者食材コード
			</td>
			<td nowrap class="tdData">
				<%=agstrShokuzaiData(CON_GSHOKUCD,xIdx)%>
			</td>
		</tr>
		<tr height="25px">
			<td nowrap align="left" class="tdCategory">
				業者食材名称
			</td>
			<td class="tdData">
				<%=agstrShokuzaiData(CON_GSHOKUNM,xIdx)%>
			</td>
		</tr>
	<!--現関連FDB商品情報-->
		<tr height="25px">
			<td nowrap align="center" class="tdCategory" colspan="2">
				現関連商品情報
			</td>
		</tr>
		<tr height="25px">
			<td nowrap width="100px" align="left" class="tdCategory">
				商品名称
			</td>
			<td class="tdData">
			<%If agstrShokuzaiData(CON_FDBNAME,xIdx)="未設定" Then%>
				<%=agstrShokuzaiData(CON_FDBNAME,xIdx)%>
			<%Else%>
			    <a href="javascript:asDetWindowOpen(<%=apintDisplyFlg%>,<%=agstrShokuzaiData(CON_FDBFLG,xIdx)%>,<%=agstrShokuzaiData(CON_GYOSHACD,xIdx)%>,
			    '<%=agstrShokuzaiData(CON_MAKERCD,xIdx)%>','<%=agstrShokuzaiData(CON_MAKERPCD,xIdx)%>','<%=agstrShokuzaiData(CON_KYOTUCD,xIdx)%>',
			    '<%=agstrShokuzaiData(CON_ITFCD,xIdx)%>','<%=agstrShokuzaiData(CON_SHOHINCD,xIdx)%>');"><%=agstrShokuzaiData(CON_FDBNAME,xIdx)%></a>
			<%End If%>
			</td>
		</tr>
	<%Next%>
	</table>
</form>
</body>
</html>
<%
End Sub
%>

<%
Function afGetKigyoKanrenData()
'************************************************************************
'*  関数名　　: Function afGetKigyoKanrenData()
'*  版数　　　: 001
'*  機能概要　: 企業ﾛｸﾞｲﾝ食材関連ﾏｽﾀ情報を取得
'*  引数　　　: 無し
'*  戻り値　　: True:取得成功 / False:取得失敗
'*  備考　　　:
'*  更新履歴　: 2010/10/14 Ver 001 新規作成  by 神田
'*			　: 2012/02/10 Rev 12.2.10  関連有無の条件にASPIT使用期間を追加 by 酒匂
'************************************************************************
Dim xSql
Dim xIdx
	
	afGetKigyoKanrenData = False
	
	xSql = ""
	xSql = xSql & " SELECT"
	'**** SELECT項目 ****
	xSql = xSql & " M_業者企業食材.業者CD,"
	xSql = xSql & " M_仕入先.仕入先略称,"
	xSql = xSql & " M_業者企業食材.業者食材CD,"
	xSql = xSql & " M_業者企業食材.業者食材名称,"
	xSql = xSql & " ISNULL(M_関連.商品名・長,'未設定') AS FDB商品名称,"
	xSql = xSql & " CASE WHEN M_関連.商品名・長 IS NULL THEN 1 ELSE 0 END AS 並び順,"
	xSql = xSql & " ISNULL(M_関連.ﾒｰｶｰｺｰﾄﾞ,'') AS ﾒｰｶｰｺｰﾄﾞ,"
	xSql = xSql & " ISNULL(M_関連.ﾒｰｶｰﾌﾟﾗｲﾍﾞｰﾄｺｰﾄﾞ,'') AS ﾒｰｶｰﾌﾟﾗｲﾍﾞｰﾄｺｰﾄﾞ,"
	xSql = xSql & " ISNULL(M_関連.共通商品ｺｰﾄﾞ,'') AS 共通商品ｺｰﾄﾞ,"
	xSql = xSql & " ISNULL(M_関連.FDBFLG,9) AS FDBFLG,"
	xSql = xSql & " ISNULL(M_関連.ITFコード,0) AS ITFｺｰﾄﾞ,"
	xSql = xSql & " ISNULL(M_関連.企業商品有無,0) AS 企業商品ﾌﾗｸﾞ"
	'**** FROMﾃｰﾌﾞﾙ ****
	xSql = xSql & " FROM M_業者企業食材 "
	' M_企業選択のJOIN 
	xSql = xSql & " INNER JOIN M_企業選択"
	xSql = xSql & "  ON  M_業者企業食材.業者CD=M_企業選択.仕入先CD"
	xSql = xSql & "  AND M_業者企業食材.企業CD=M_企業選択.企業CD "
	' M_仕入先のJOIN
	xSql = xSql & " LEFT JOIN M_仕入先"
	xSql = xSql & "  ON M_業者企業食材.業者CD = M_仕入先.仕入先CD"
	' 商品関連,商品情報のJOIN
	xSql = xSql & " LEFT JOIN ("
	xSql = xSql &			" SELECT ISNULL(WK_関連_企業.業者CD,WK_関連.業者CD) AS 業者CD"
	xSql = xSql &			" ,ISNULL(WK_関連_企業.企業CD,WK_関連.企業CD) AS 企業CD"
	xSql = xSql &			" ,ISNULL(WK_関連_企業.業者食材CD,WK_関連.業者食材CD) AS 業者食材CD"
	xSql = xSql &			" ,ISNULL(WK_関連_企業.ﾒｰｶｰｺｰﾄﾞ,WK_関連.ﾒｰｶｰｺｰﾄﾞ) AS ﾒｰｶｰｺｰﾄﾞ"
	xSql = xSql &			" ,ISNULL(WK_関連_企業.ﾒｰｶｰﾌﾟﾗｲﾍﾞｰﾄｺｰﾄﾞ,WK_関連.ﾒｰｶｰﾌﾟﾗｲﾍﾞｰﾄｺｰﾄﾞ) AS ﾒｰｶｰﾌﾟﾗｲﾍﾞｰﾄｺｰﾄﾞ"
	xSql = xSql &			" ,ISNULL(WK_関連_企業.共通商品ｺｰﾄﾞ,WK_関連.共通商品ｺｰﾄﾞ) AS 共通商品ｺｰﾄﾞ"
	xSql = xSql &			" ,ISNULL(WK_関連_企業.ITFｺｰﾄﾞ,WK_関連.ITFｺｰﾄﾞ) AS ITFｺｰﾄﾞ"
	xSql = xSql &			" ,ISNULL(WK_関連_企業.FDBFLG,WK_関連.FDBFLG) AS FDBFLG"
	xSql = xSql &			" ,ISNULL(WK_関連_企業.商品情報有無,WK_関連.商品情報有無) AS 商品情報有無"
	xSql = xSql &			" ,ISNULL(WK_関連_企業.商品名・長,WK_関連.商品名・長) AS 商品名・長"
	xSql = xSql &			" ,CASE WHEN WK_関連_企業.企業CD IS NULL THEN 0 ELSE 1 END AS 企業関連ﾌﾗｸﾞ"
	xSql = xSql &			" ,WK_関連_企業.企業商品有無"
	xSql = xSql &			" FROM"
	xSql = xSql &			" ("
	xSql = xSql &				" SELECT M_FDB商品関連.*"
	xSql = xSql &				"      , CASE WHEN M_FDB商品情報_商品基本他.業者CD Is Not Null "
	xSql = xSql &				"             THEN 1"
	xSql = xSql &				"             ELSE 0 END As 商品情報有無"
	xSql = xSql &				"      , ISNULL(M_FDB商品情報_商品基本他.商品名・長,'') AS 商品名・長"
	xSql = xSql &				"      , 0 AS 企業商品有無"
	xSql = xSql &				" FROM M_FDB商品関連"
	xSql = xSql &				" INNER JOIN"
	xSql = xSql &				"        (SELECT MAX(企業CD) AS 企業CD,業者CD , 業者食材CD"
	xSql = xSql &				"         FROM M_FDB商品関連"
	xSql = xSql &				"         WHERE (企業CD = " & aplngKigyoCd & " OR 企業CD = 0)"
	xSql = xSql &				"         GROUP BY 業者CD , 業者食材CD"
	xSql = xSql &				"        ) WK_TBL"
	xSql = xSql &				"   ON M_FDB商品関連.企業CD = WK_TBL.企業CD"
	xSql = xSql &				"  AND M_FDB商品関連.業者CD = WK_TBL.業者CD"
	xSql = xSql &				"  AND M_FDB商品関連.業者食材CD = WK_TBL.業者食材CD"
	xSql = xSql &				" LEFT JOIN"
	xSql = xSql &				" M_FDB商品情報_商品基本他"
	xSql = xSql &				"   ON M_FDB商品関連.ﾒｰｶｰｺｰﾄﾞ = M_FDB商品情報_商品基本他.ﾒｰｶｰｺｰﾄﾞ"
	xSql = xSql &				"  AND M_FDB商品関連.ﾒｰｶｰﾌﾟﾗｲﾍﾞｰﾄｺｰﾄﾞ = M_FDB商品情報_商品基本他.ﾒｰｶｰﾌﾟﾗｲﾍﾞｰﾄｺｰﾄﾞ"
	xSql = xSql &				"  AND M_FDB商品関連.共通商品ｺｰﾄﾞ = M_FDB商品情報_商品基本他.共通商品ｺｰﾄﾞ"
	xSql = xSql &				"  AND M_FDB商品情報_商品基本他.業者CD = (SELECT CASE WHEN M_FDB商品関連.FDBFLG = 1 THEN 0 ELSE M_FDB商品関連.業者CD END )"
	xSql = xSql &				" LEFT JOIN"
	xSql = xSql &				" M_FDBASPIT使用期間 WITH(NOLOCK)" 'ASPIT使用期間考慮
	xSql = xSql &				"   ON M_FDB商品情報_商品基本他.業者CD = M_FDBASPIT使用期間.業者CD"
	xSql = xSql &				"  AND M_FDB商品情報_商品基本他.メーカーコード = M_FDBASPIT使用期間.メーカーコード"
	xSql = xSql &				"  AND M_FDB商品情報_商品基本他.メーカープライベートコード = M_FDBASPIT使用期間.メーカープライベートコード"
	xSql = xSql &				"  AND M_FDB商品情報_商品基本他.共通商品コード = M_FDBASPIT使用期間.共通商品コード"
	xSql = xSql &				" WHERE (M_FDB商品関連.企業CD = " & aplngKigyoCd & " OR M_FDB商品関連.企業CD = 0)"
	xSql = xSql &               "   AND CASE WHEN IsNull(M_FDBASPIT使用期間.ASPIT使用開始日, '') = ''"
	xSql = xSql &               "         THEN '0000/00/00'"
	xSql = xSql &               "         ELSE M_FDBASPIT使用期間.ASPIT使用開始日"
	xSql = xSql &               "       END <= '" & Format(now(),"yyyy/mm/dd") & "'"
	xSql = xSql &               "   AND CASE WHEN IsNull(M_FDBASPIT使用期間.ASPIT使用終了日, '') = ''"
	xSql = xSql &               "         THEN '9999/99/99'"
	xSql = xSql &               "         ELSE M_FDBASPIT使用期間.ASPIT使用終了日"
	xSql = xSql &               "       END >= '" & Format(DateAdd("yyyy",-1,now()),"yyyy/mm/dd") & "'"	'終了日＋1年まで	
	xSql = xSql &			" ) WK_関連"
	xSql = xSql &			" FULL OUTER JOIN"
	xSql = xSql &			" ("
	xSql = xSql &				" SELECT M_FDB商品関連_企業.*"
	xSql = xSql &				"      , CASE WHEN M_FDB商品情報_商品基本他.業者CD Is Not Null OR M_FDB商品情報_商品基本他_企業.企業CD Is Not Null"
	xSql = xSql &				"             THEN 1"
	xSql = xSql &				"             ELSE 0 END As 商品情報有無"
	xSql = xSql &				"      , ISNULL(M_FDB商品情報_商品基本他_企業.商品名・長,ISNULL(M_FDB商品情報_商品基本他.商品名・長,'')) AS 商品名・長"
	xSql = xSql &				"      , CASE WHEN M_FDB商品情報_商品基本他_企業.企業CD IS NOT NULL THEN 1 ELSE 0 END AS 企業商品有無"
	xSql = xSql &				" FROM M_FDB商品関連_企業"
	xSql = xSql &				" INNER JOIN"
	xSql = xSql &					"        (SELECT MAX(企業CD) AS 企業CD,業者CD , 業者食材CD"
	xSql = xSql &					"           FROM M_FDB商品関連_企業"
	xSql = xSql &					"          WHERE (企業CD = " & aplngKigyoCd & " OR 企業CD = 0)"
	xSql = xSql &					"         GROUP BY 業者CD , 業者食材CD"
	xSql = xSql &					"        ) WK_TBL"
	xSql = xSql &				"   ON M_FDB商品関連_企業.企業CD = WK_TBL.企業CD"
	xSql = xSql &				"  AND M_FDB商品関連_企業.業者CD = WK_TBL.業者CD"
	xSql = xSql &				"  AND M_FDB商品関連_企業.業者食材CD = WK_TBL.業者食材CD"
	xSql = xSql &				" LEFT JOIN"
	xSql = xSql &				" M_FDB商品情報_商品基本他"
	xSql = xSql &				"  ON M_FDB商品関連_企業.ﾒｰｶｰｺｰﾄﾞ = M_FDB商品情報_商品基本他.ﾒｰｶｰｺｰﾄﾞ"
	xSql = xSql &				"  AND M_FDB商品関連_企業.ﾒｰｶｰﾌﾟﾗｲﾍﾞｰﾄｺｰﾄﾞ = M_FDB商品情報_商品基本他.ﾒｰｶｰﾌﾟﾗｲﾍﾞｰﾄｺｰﾄﾞ"
	xSql = xSql &				"  AND M_FDB商品関連_企業.共通商品ｺｰﾄﾞ = M_FDB商品情報_商品基本他.共通商品ｺｰﾄﾞ"
	xSql = xSql &				"  AND M_FDB商品情報_商品基本他.業者CD = (SELECT CASE WHEN M_FDB商品関連_企業.FDBFLG = 1 THEN 0 ELSE M_FDB商品関連_企業.業者CD END )"
	xSql = xSql &				" LEFT JOIN"
	xSql = xSql &				" M_FDB商品情報_商品基本他_企業"
	xSql = xSql &				"   ON M_FDB商品関連_企業.企業CD = M_FDB商品情報_商品基本他_企業.企業CD"
	xSql = xSql &				"  AND M_FDB商品関連_企業.ﾒｰｶｰｺｰﾄﾞ = M_FDB商品情報_商品基本他_企業.ﾒｰｶｰｺｰﾄﾞ"
	xSql = xSql &				"  AND M_FDB商品関連_企業.ﾒｰｶｰﾌﾟﾗｲﾍﾞｰﾄｺｰﾄﾞ = M_FDB商品情報_商品基本他_企業.ﾒｰｶｰﾌﾟﾗｲﾍﾞｰﾄｺｰﾄﾞ"
	xSql = xSql &				"  AND M_FDB商品関連_企業.共通商品ｺｰﾄﾞ = M_FDB商品情報_商品基本他_企業.共通商品ｺｰﾄﾞ"
	xSql = xSql &				"  AND M_FDB商品情報_商品基本他_企業.企業CD = (SELECT CASE WHEN M_FDB商品関連_企業.FDBFLG = 1 THEN 0 ELSE M_FDB商品関連_企業.企業CD END )"
	xSql = xSql &				" LEFT JOIN"
	xSql = xSql &				" M_FDBASPIT使用期間_企業 M_FDBASPIT使用期間 WITH(NOLOCK)" 'ASPIT使用期間考慮
	xSql = xSql &				"   ON ISNULL(M_FDB商品情報_商品基本他_企業.企業CD,M_FDB商品情報_商品基本他.業者CD) = M_FDBASPIT使用期間.企業CD"
	xSql = xSql &				"  AND M_FDB商品関連_企業.メーカーコード = M_FDBASPIT使用期間.メーカーコード"
	xSql = xSql &				"  AND M_FDB商品関連_企業.メーカープライベートコード = M_FDBASPIT使用期間.メーカープライベートコード"
	xSql = xSql &				"  AND M_FDB商品関連_企業.共通商品コード = M_FDBASPIT使用期間.共通商品コード"	
	xSql = xSql &				" WHERE (M_FDB商品関連_企業.企業CD = " & aplngKigyoCd & " OR M_FDB商品関連_企業.企業CD = 0)"
	xSql = xSql &               "   AND CASE WHEN IsNull(M_FDBASPIT使用期間.ASPIT使用開始日, '') = ''"
	xSql = xSql &               "         THEN '0000/00/00'"
	xSql = xSql &               "         ELSE M_FDBASPIT使用期間.ASPIT使用開始日"
	xSql = xSql &               "       END <= '" & Format(now(),"yyyy/mm/dd") & "'"
	xSql = xSql &               "   AND CASE WHEN IsNull(M_FDBASPIT使用期間.ASPIT使用終了日, '') = ''"
	xSql = xSql &               "         THEN '9999/99/99'"
	xSql = xSql &               "         ELSE M_FDBASPIT使用期間.ASPIT使用終了日"
	xSql = xSql &               "       END >= '" & Format(now(),"yyyy/mm/dd") & "'" '終了日当日まで
	xSql = xSql &			" ) WK_関連_企業"
	xSql = xSql &			"  ON WK_関連.業者CD = WK_関連_企業.業者CD"
	xSql = xSql &			"  AND WK_関連.業者食材CD = WK_関連_企業.業者食材CD"
	xSql = xSql & " ) M_関連"
	xSql = xSql & "  ON M_業者企業食材.業者食材CD = M_関連.業者食材CD"
	xSql = xSql & " AND M_業者企業食材.業者CD = M_関連.業者CD"
	xSql = xSql & " AND (M_業者企業食材.企業CD = M_関連.企業CD OR M_関連.企業CD = 0)"
	'**** 条件式 ****
	xSql = xSql & " WHERE M_業者企業食材.企業CD = " & aplngKigyoCd
	xSql = xSql & " AND M_業者企業食材.企業食材CD = '" & aglngShokuzaiCd & "'"
	xSql = xSql & " AND M_業者企業食材.企業食材名称 = '" & agstrShokuzaiNm & "'"
	xSql = xSql & " AND ("
	For xIdx = 0 To Ubound(aplngGyosyaCd)
		If xIdx = 0 Then
			xSql = xSql &	 " (M_業者企業食材.業者CD = " & aplngGyosyaCd(xIdx)
			xSql = xSql & " AND M_業者企業食材.業者食材CD = '" & aplngGShokuCd(xIdx) & "')"
		Else
			xSql = xSql & " OR (M_業者企業食材.業者CD = " & aplngGyosyaCd(xIdx)
			xSql = xSql & " AND M_業者企業食材.業者食材CD = '" & aplngGShokuCd(xIdx) & "')"
		End If
	Next
	xSql = xSql & " )"
	'**** 表示順 ****
	xSql = xSql & " ORDER BY M_業者企業食材.業者CD,並び順,FDB商品名称"
    
    '検索データの取得
	Select Case cfMkArraySearchData(xSql,aglngShokuzaiCnt,agstrShokuzaiData,false)
	Case SQL_DATA_NONE,SQL_DATA_DEL
	'データ無し処理
		Call asErrorHTML(SQL_DATA_NONE)
		Exit Function
	Case SQL_NG
	'Dbエラー時処理
		Call csOutputLogTxt(err.number, "asEditHtml(list.asp):" & err.Description & "【SQL】" & xStr, "Error","fmf030")
		Call asErrorHTML(SQL_NG)
		Exit Function
	End Select
	
	afGetKigyoKanrenData = True

End Function
%>

<%
Sub asErrorHTML(pNum)
'************************************************************************
'*  関数名　　: Sub asErrorHTML() 
'*  版数　　　: 001
'*  機能概要　: DBエラー時のHTML文作成
'*  引数　　　: pNum エラーの種類
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2008/12/15 Rev 8.12.15 新規作成  by 北原
'************************************************************************
Dim xMsg		'エラーメッセージ

	'HTML作成
	select case pNum
	case SQL_DATA_NONE 
		xMsg = "検索データはありませんでした"
	case else
		xMsg = "データベースエラー(管理者に問い合わせてください)"
	end select
	
%>
<body> 
	<table class="tblCommand" align="center" height="100%" width="100%">
	<tr align="center">
		<td nowrap align="center"><font color="red"><strong><%=xMsg%><strong></font></td></tr>
	</table>

</body>
</html>
<%
end sub
%>

<%
Sub asJavascript()
'************************************************************************
'*  関数名　　: Sub asJavascript() 
'*  版数　　　: 001
'*  機能概要　: JavaScript関数呼び出し
'*  引数　　　: 
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴  : 2008/12/15 Rev 8.12.15 新規作成  by 北原
'*  更新履歴  : 2009/1/15 Rev 8.12.15 新規作成  by 北原
'************************************************************************
%>

<script language="javascript">
<!--

	history.forward(); 
	
	
//詳細画面ｳｲﾝﾄﾞｳを開く
var apDetWin;
var apDisplyFlg;
function asDetWindowOpen(xDisplyFlg,xFdbFlg,xGyosyaCd,xMakerCD,xMakerPriCd,xComItemCd,xITFCode,xOwnRegistflg)
{
var url
var option
var xPrm
var xNewGyosyaCd

   	//FDB商品のときは0,それ以外のときは登録業者CDを業者CDに渡す
	if (xFdbFlg=='1'){
		xNewGyosyaCd = 0;
	}else{
		xNewGyosyaCd = xGyosyaCd;
	}

	ajDetWindowChk();
	//表示ﾌﾗｸﾞ(apDisplyFlg)1;更新ﾓｰﾄﾞ 2;閲覧ﾓｰﾄﾞ
	xPrm ="OwnRegistFlg=" + xOwnRegistflg + "&GyosyaCd=" + xNewGyosyaCd + "&HyojiFlg=" + xDisplyFlg + "&MakerCd=" + xMakerCD + "&MakerPrvCd=" + xMakerPriCd + "&CmGoodsCd=" + xComItemCd + "&hidITFCode=" + xITFCode
	url = '../fmf020/default.asp?' + xPrm

	option = 'top=0,left=0,width=1050,height=650,' 
	option = option + 'status=yes, toolbar=no, location=no, menubar=no, scrollbars=yes, resizable=yes'
	
	apDetWin = window.open(url,'DetWin',option)
}

//詳細画面ｳｲﾝﾄﾞｳを閉じる
function ajDetWindowChk()
{
	if (apDetWin==null){
		return true;	}
	if (apDetWin.closed){
		return true;
	}else{
		apDetWin.close();}
}

-->
</script>

<%
end sub
%>
