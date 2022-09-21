<%@ Language=VBScript %><% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<%
'************************************************************************
'*  ファイル名　  : update.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 表画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2002/07/19 Ver 001 版数を001とする  by 中本
'*  更新履歴　　　: 2009/04/14 rev 9.4.14 文字化け対策の為ヘッダの一修正  by 山村
'*  更新履歴　　　: 2011/04/05 rev 11.4.5 新業者食材名称が表示されていないバグ修正  by 土井
'************************************************************************

%>
<html><head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = MASTER_STYLESHEET %>">
</head>

<%
Dim agstrPhase				'フェイズ
Dim agintError				'エラーCD
Dim agstrKigyoCd			'引継ぎ企業CD
Dim agstrSyokuzaiCd			'引継ぎ食材CD
Dim agstrSyokuzaiID			'引継ぎ食材ID
Dim agstrShiireTbl()		'仕入先表示用配列
Dim agstrSyokuzaiTbl()		'業者食材表示用配列
Dim agstrShiireTbl_New()	'仕入先表示用配列
Dim agstrSyokuzaiTbl_New()	'業者食材表示用配列

Dim agstrDefWkCd			'初期表示地区CD
Dim agstrDefWkNm			'初期表示地区名
Dim agstrDefShiireCd		'初期表示仕入先CD(旧)
Dim agstrDefShiireNm		'初期表示仕入先CD(旧)
Dim agstrDefGSyokuzaiCd		'初期表示食材CD(旧)
Dim agstrDefGSyokuzaiNm		'初期表示食材名(旧)
Dim agstrDefShiireCd_New	'初期表示仕入先CD(新)
Dim agstrDefShiireNm_New	'初期表示仕入先CD(新)
Dim agstrDefGSyokuzaiCd_New	'初期表示食材CD(新)
Dim agstrDefGSyokuzaiNm_New	'初期表示食材名(新)
Dim agstrDefKaishibi		'初期表示新仕入先開始日
Dim agstrSyuseiNo			'修正行
Dim xTemp					'Temp変数
Dim i						'カウンタ
Dim j						'カウンタ
Dim k						'カウンタ

Dim agstrSentaku			'営業所・店舗選択ﾌﾗｸﾞ
Dim aglngHyoujikensu		'明細部に表示件数
Dim	aglngRcdNum
Dim	agintKensakuHoko
Dim aglngTenpoCd			'店舗CD
Dim aglngChikuCd			'営業所CD
Dim aglngKbn				'更新区分

dim agintChangeMeisai		'更新明細行
Dim agintShiireDataCnt
Dim agintGShokuDataCnt

Dim agSyokuFlg				'ﾊﾟﾗﾒｰﾀで渡された食材IDの選択店舗での使用可能ﾌﾗｸﾞ

'メイン
call asMain
%>

<%	
Sub asMain()

	'セッションチェック
	if not cfSessionChk then exit sub
	
	agstrKigyoCd = Session("wk_ComCD")										'引継ぎ企業CD
	agstrSyokuzaiCd = Request("hidSyokuzaiCd")								'引継ぎ食材CD
	agstrSyokuzaiID = Request("hidSyokuzaiID")								'引継ぎ食材ID
	
	agintError = 0															'エラーコード(初期化)
	agstrPhase = Request("hidPhase")

	agstrSentaku=Request("chkSel")											'営業所・店舗選択ﾌﾗｸﾞ
	aglngHyoujikensu=Request("hidHyojiKensu")								'明細部に表示件数
	aglngRcdNum=Request("hidRecNum")
	agintKensakuHoko=Request("hidKensakuHoukou")

	agstrSyuseiNo			= Request("hidIndex")							'修正行
	aglngKbn				= Request("hidKBN" & agstrSyuseiNo)				'企業or地区or店舗	
	agstrDefWkCd			= Request("hidWKCd" & agstrSyuseiNo)			'初期表示地区CD
	agstrDefWkNm			= Request("hidWKNm" & agstrSyuseiNo)

	agSyokuFlg = 0

	if agstrSyokuzaiID = "" then
		agstrDefShiireCd		= Request("hidShiireCd" & agstrSyuseiNo)		'初期表示仕入先CD(旧)
		agstrDefGSyokuzaiCd		= Request("hidGSyokuzaiCd" & agstrSyuseiNo)		'初期表示食材CD(旧)
		if isnull(Request("hidShiireCd" & agstrSyuseiNo)) = true or Request("hidShiireCd" & agstrSyuseiNo) = "0" or Request("hidShiireCd" & agstrSyuseiNo) = "" then
			agstrDefShiireCd_New	= 0
			agstrDefGSyokuzaiCd_New	= 0											'初期表示食材CD(新)
			agstrDefKaishibi		= ""										'初期表示新仕入先開始日
		else
			agstrDefShiireCd_New	= Request("hidShiireCd_New" & agstrSyuseiNo)	'初期表示仕入先CD(新)
			'Rev 11.4.5 edit
			'agstrDefGSyokuzaiCd_New	= Request("hidGSyokuzaiCd" & agstrSyuseiNo)	'初期表示食材CD(新)
			agstrDefGSyokuzaiCd_New	= Request("hidGSyokuzaiCd_New" & agstrSyuseiNo)	'初期表示食材CD(新)
			agstrDefKaishibi		= Request("hidKaishibi" & agstrSyuseiNo)	'初期表示新仕入先開始日
		end if
		
		'旧仕入先が設定されていない場合は上の階層より取得
		if isnull(Request("hidShiireCd" & agstrSyuseiNo)) = true or Request("hidShiireCd" & agstrSyuseiNo) = "" then
			if afGetNewGSyokuzai(1) = false then exit sub
		else
			'設定されている場合は旧・新をそのままｾｯﾄ
			agstrDefShiireCd	= Request("hidShiireCd" & agstrSyuseiNo)		'初期表示仕入先CD(旧)
			agstrDefGSyokuzaiCd	= Request("hidGSyokuzaiCd" & agstrSyuseiNo)		'初期表示食材CD(旧)
		end if		

		'ﾘｽﾄﾎﾞｯｸｽ用ﾃﾞｰﾀ取得
		if afGetData = false then exit sub
	else
		'①旧仕入先ｾｯﾄ
		'新仕入先が開始している場合は新仕入先開始日をｾｯﾄ
		if format(now,"yyyy/mm/dd")>=Request("hidKaishibi" & agstrSyuseiNo) _
		   and Request("hidKaishibi" & agstrSyuseiNo) <> "" and Request("hidKaishibi" & agstrSyuseiNo) <> "9999/99/99" then
			agstrDefShiireCd		= Request("hidShiireCd_New" & agstrSyuseiNo)	'初期表示仕入先CD(旧)
			agstrDefShiireNm		= Request("hidShiireNm_New" & agstrSyuseiNo)	'初期表示仕入先CD(旧)
			agstrDefGSyokuzaiCd		= Request("hidGSyokuzaiCd_New" & agstrSyuseiNo)	'初期表示食材CD(旧)
		else
			'旧仕入先が設定されていない場合は上の階層より取得
			if isnull(Request("hidShiireCd" & agstrSyuseiNo)) = true or Request("hidShiireCd" & agstrSyuseiNo) = "" then
				if afGetNewGSyokuzai(1) = false then exit sub
			else
				'設定されている場合は旧仕入先をｾｯﾄ
				agstrDefShiireCd	= Request("hidShiireCd" & agstrSyuseiNo)		'初期表示仕入先CD(旧)
				agstrDefShiireNm	= Request("hidShiireNm" & agstrSyuseiNo)		'初期表示仕入先CD(旧)
				agstrDefGSyokuzaiCd	= Request("hidGSyokuzaiCd" & agstrSyuseiNo)		'初期表示食材CD(旧)
			end if
		end if
		
		'店舗を選択時、決定した仕入先が店舗で使用可能かﾁｪｯｸ
		if aglngKbn = "1" then
			if afChkShiiresaki() = false then exit sub	
		end if

		'②新仕入先ｾｯﾄ・・・M_業者企業食材より取得
		if afGetNewGSyokuzai(0) = false then exit sub

		'初期表示食材名称(旧)
		if afGetGSyokuzaiNm(agstrDefShiireCd,agstrDefGSyokuzaiCd,agstrDefGSyokuzaiNm) = false then exit sub

	end if
		
	'HTML出力
	call asMakeHTML	

End sub
%>

<%
function afGetData()
'************************************************************************
'*  関数名　　: function afGetData() 
'*  版数　　　: 001
'*  機能概要　: ﾘｽﾄﾎﾞｯｸｽ用データを取得
'*  引数　　　: 無し
'*  戻り値　　: True 成功, False 失敗
'*  備考　　　:
'*  更新履歴　: 2002/07/23 Ver 001 版数を001とする  by 中本
'*  更新履歴　: 2006/09/08 Ver 002 承認済みの食材のみ表示するように修正  by 山村
'************************************************************************
	Dim apIdx
	Dim apMsg

	afGetData = false
	
	'M_企業仕入先からデータ取得
	xStr = "SELECT M_企業仕入先.仕入先CD,M_企業仕入先.仕入先略称 FROM M_企業仕入先 INNER JOIN "
	xStr = xStr & "(SELECT 業者CD FROM M_業者企業食材"
	xStr = xStr & " WHERE 企業CD = " & agstrKigyoCd & " AND 企業食材CD='" & agstrSyokuzaiCd & "'"
	xStr = xStr & "   AND 企業反映日付<>'' GROUP BY 業者CD) as M_業者企業食材 ON"
	xStr = xStr & " M_企業仕入先.仕入先CD = M_業者企業食材.業者CD "
	if aglngKbn = "1" then
		xStr = xStr & " INNER JOIN (SELECT 仕入先CD FROM M_店舗仕入先選択"
		xStr = xStr & " WHERE 企業CD = " & agstrKigyoCd & " AND 店舗CD =" & agstrDefWkCd & " GROUP BY 仕入先CD) AS M_店舗仕入先選択 ON"
		xStr = xStr & " M_企業仕入先.仕入先CD = M_店舗仕入先選択.仕入先CD "
	end if
	xStr = xStr & "WHERE M_企業仕入先.企業CD = " & agstrKigyoCd & " "
	xStr = xStr & "ORDER BY M_企業仕入先.仕入先CD"
	select case cfMkArraySearchData(xStr,agintShiireDataCnt,agstrShiireTbl,true)	
	case SQL_DATA_NONE
		if aglngKbn = "1" then
			apMsg = "店舗"
		else
			apMsg = "地区"
		end if
		call asMsgHTML("この" & apMsg & "に設定できる食材はありません","")
		exit function
	case SQL_NG
	'エラー
		call asMsgHTML("処理がタイムアウトになりました","時間をおいて再度実行してください")
		exit function
	end select
	
	'M_業者企業食材からデータ取得
	xStr = "SELECT M_業者企業食材.業者CD,M_業者企業食材.業者食材CD,M_業者企業食材.業者食材名称 FROM M_業者企業食材"
	if aglngKbn = "1" then
		xStr = xStr & " INNER JOIN (SELECT 仕入先CD FROM M_店舗仕入先選択"
		xStr = xStr & " WHERE 企業CD = " & agstrKigyoCd & " AND 店舗CD =" & agstrDefWkCd & " GROUP BY 仕入先CD) AS M_店舗仕入先選択 ON"
		xStr = xStr & " M_業者企業食材.業者CD = M_店舗仕入先選択.仕入先CD "
	end if	
	xStr = xStr & " WHERE M_業者企業食材.企業CD = " & agstrKigyoCd & " AND M_業者企業食材.企業食材CD='" & agstrSyokuzaiCd & "'"
	xStr = xStr & "   AND 企業反映日付<>''"
	xStr = xStr & " ORDER BY M_業者企業食材.業者CD,M_業者企業食材.業者食材CD"
	select case cfMkArraySearchData(xStr,agintGShokuDataCnt,agstrSyokuzaiTbl,true)		
	case SQL_DATA_NONE
		call asMsgHTML("業者企業食材マスタに必要なデータが存在しませんでした","")
		exit function
	case SQL_NG
	'エラー
		call asMsgHTML("処理がタイムアウトになりました","時間をおいて再度実行してください")
		exit function
	end select

    '仕入先ドロップダウンリスト用配列作成
	call csMoveArray(agstrShiireTbl,cgintFirst)					    '配列セット(仕入先)
	cgstrSecondValueNm	= "valGSyokuzai"							'廃棄理由リストボックスVALUE JAVA格納配列名
	cgstrSecondTextNm = "txtGSyokuzai"								'廃棄理由リストボックスTEXT JAVA格納配列名
	cgstrSecondCountNm	= "cntGSyokuzai"							'廃棄理由リスト組織上位毎カウント JAVA格納配列名
	call csMoveArray(agstrSyokuzaiTbl,cgintSecond)					'配列セット(業者食材)
	call csMakeSecondArray(SQL_SUCCESS,agintGShokuDataCnt,0,0,1,2)	'Java配列セット
	call csChgSecondListValue

    '新仕入先ドロップダウンリスト用配列作成
	Redim agstrShiireTbl_New(ubound(agstrShiireTbl),ubound(agstrShiireTbl,2)+1)
	agstrShiireTbl_New(0,0)="0"
	agstrShiireTbl_New(1,0)="選択なし"
	for apIdx = 0 to ubound(agstrShiireTbl,2)
		agstrShiireTbl_New(0,apIdx+1)=agstrShiireTbl(0,apIdx)
		agstrShiireTbl_New(1,apIdx+1)=agstrShiireTbl(1,apIdx)
	next
	call csMoveArray(agstrShiireTbl_New,cgintFirst)					 '配列セット(仕入先)

	Redim agstrSyokuzaiTbl_New(ubound(agstrSyokuzaiTbl),ubound(agstrSyokuzaiTbl,2)+1)
	agstrSyokuzaiTbl_New(0,0)="0"
	agstrSyokuzaiTbl_New(1,0)="0"
	agstrSyokuzaiTbl_New(2,0)="選択なし"
	for apIdx = 0 to ubound(agstrSyokuzaiTbl,2)
		agstrSyokuzaiTbl_New(0,apIdx+1)=agstrSyokuzaiTbl(0,apIdx)
		agstrSyokuzaiTbl_New(1,apIdx+1)=agstrSyokuzaiTbl(1,apIdx)
		agstrSyokuzaiTbl_New(2,apIdx+1)=agstrSyokuzaiTbl(2,apIdx)
	next
	cgstrSecondValueNm	= "valGSyokuzai_New"							'廃棄理由リストボックスVALUE JAVA格納配列名
	cgstrSecondTextNm = "txtGSyokuzai_New"								'廃棄理由リストボックスTEXT JAVA格納配列名
	cgstrSecondCountNm	= "cntGSyokuzai_New"							'廃棄理由リスト組織上位毎カウント JAVA格納配列名
	call csMoveArray(agstrSyokuzaiTbl_New,cgintSecond)					'配列セット(業者食材)
	call csMakeSecondArray(SQL_SUCCESS,agintGShokuDataCnt+1,0,0,1,2)	'Java配列セット
	call csChgSecondListValue
	
	afGetData = true

End function
%>

<%
Sub asMakeHTML()
'************************************************************************
'*  関数名　　: Sub asMakeHTML() 
'*  版数　　　: 001
'*  機能概要　: 表示配列のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/07/24 Ver 001 版数を001とする  by 中本
'************************************************************************
	Dim apWkNm

	select case	aglngKbn
	case "1"
		apWkNm = "店舗名"
	case "2"
		apWkNm = "地区名"
	case "3"
		apWkNm = "企業名"
	end select

%>
<%if agstrSyokuzaiID = "" then%>
	<body onload="csChgSecondListValue(frmKoushin.selGShokuzai,frmKoushin.selShiire.selectedIndex,'<%=agstrDefGSyokuzaiCd%>',false,false,valGSyokuzai,txtGSyokuzai,cntGSyokuzai);csChgSecondListValue(frmKoushin.selGShokuzai_New,frmKoushin.selShiire_New.selectedIndex,'<%=agstrDefGSyokuzaiCd_New%>',false,false,valGSyokuzai_New,txtGSyokuzai_New,cntGSyokuzai_New);">
<%else%>
	<body onload="" OnUnload="">
<%end if%>

<table WIDTH="100%" HEIGHT="100%" ALIGN="center" BORDER="0" CELLSPACING="0" CELLPADDING="0"><tr><td NOWRAP align="center" valign="top">
<form action="table.asp" method="post" name="frmKoushin" target="fraTable"><!--データ更新フォーム-->
<table BORDER="1" CELLSPACING="1" CELLPADDING="1" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
<tr>
	<td bgcolor="<% = MASTER_TABLE_TITLE %>" width="210px" height="20px" nowrap align="left">
		<font color="white"><%=apWkNm%></font></td>
	<td bgcolor="<% = MASTER_TABLE_TITLE %>" width="210px" height="20px" nowrap align="left">
		<font color="white">仕入先名</font></td>
	<td bgcolor="<% = MASTER_TABLE_TITLE %>" width="275px" height="20px" nowrap align="left">
		<font color="white">業者食材名</font></td>
	<td bgcolor="<% = MASTER_TABLE_TITLE %>" width="50px" height="20px" nowrap align="center" rowspan="2">
		<font color="white">更新</font></td></tr><tr>
	<td bgcolor="<% = MASTER_TABLE_TITLE %>" height="20px" nowrap align="left">
		<font color="white">新仕入先開始日</font></td>
	<td bgcolor="<% = MASTER_TABLE_TITLE %>" height="20px" nowrap align="left">
		<font color="white">新仕入先名</font></td>
	<td bgcolor="<% = MASTER_TABLE_TITLE %>" height="20px" nowrap align="left">
		<font color="white">新業者食材名</font></td>
</tr>
<tr>
	<td bgcolor="<% = MASTER_TABLE_FIELD %>" height="20px" nowrap align="left">
		<% = cfSetSpace(agstrDefWkNm) %></td>
<%if agstrSyokuzaiID = "" then%>
		<td bgcolor="<% = MASTER_TABLE_FIELD %>" height="20px" nowrap align="left">
		<select size="1" name="selShiire" style="WIDTH:100%" onchange="csChgSecondListValue(frmKoushin.selGShokuzai,frmKoushin.selShiire.selectedIndex,null,false,false,valGSyokuzai,txtGSyokuzai,cntGSyokuzai)">
		<% if agstrDefShiireCd = "0" or agstrDefShiireCd = "" then%>				 
		<%		call csMakeList(agstrShiireTbl,0,1,null,false,agintShiireDataCnt) %>
		<% else%>
		<%		call csMakeList(agstrShiireTbl,0,1,agstrDefShiireCd,false,agintShiireDataCnt) %>
		<% end if%>
		</select></td>
		<td bgcolor="<% = MASTER_TABLE_FIELD %>" height="20px" nowrap align="left">
		<select size="1" name="selGShokuzai" style="WIDTH:100%"></select></td>
<%else%>
		<td bgcolor="<% = MASTER_TABLE_FIELD %>" height="20px" nowrap align="left">
			<% = cfSetSpace(agstrDefShiireNm) %></td>
		<td bgcolor="<% = MASTER_TABLE_FIELD %>" height="20px" nowrap align="left">
			<% = cfSetSpace(agstrDefGSyokuzaiNm)%></td>
		<input type="hidden" name="selShiire"		 value="<%=cfSetSpace(agstrDefShiireCd)%>">
		<input type="hidden" name="selGShokuzai"	 value="<%=cfSetSpace(agstrDefGSyokuzaiCd)%>">
<%end if%>
	<td bgcolor="<% = MASTER_TABLE_FIELD %>" height="20px" nowrap align="left" rowspan="2">
	<%select case aglngKbn
	case "1","2"'店舗または地区選択時は削除ﾎﾞﾀﾝ押下可能%>
		<input type="button" value="更新" style="HEIGHT: 23px; WIDTH: 50px" onclick="KoushinKaishi(0);" id=button1 name=button1><br>
		<input type="button" value="削除" style="HEIGHT: 23px; WIDTH: 50px" onclick="KoushinKaishi(1);" id=button2 name=button2>
	<%case "3"	'企業選択時%>
		<input type="button" value="更新" style="HEIGHT: 23px; WIDTH: 50px" onclick="KoushinKaishi(0);" id=button3 name=button3><br>
		<input type="button" value="削除" style="HEIGHT: 23px; WIDTH: 50px" disabled id=button4 name=button4>
	<%end select%>
	</td>
</tr>
<tr>
	<td bgcolor="<% = MASTER_TABLE_FIELD %>" height="20px" nowrap align="left">
<%if agSyokuFlg = 1 then%>
		<input name="selYear" style="WIDTH: 40px;  text-align:right" value="" maxlength="0" disabled>年
		<select name="selMonth" style="WIDTH: 40px"><option value="0" selected disabled></option></select>月
		<select name="selDay" style="WIDTH: 40px"><option value="0" selected  disabled></option></select>日
<%else%>	
	<%	if agstrDefKaishibi = "" or agstrDefKaishibi = "9999/99/99" or _
	       (agstrSyokuzaiID <> "" and agstrDefKaishibi<>"" and agstrDefKaishibi<format(now,"yyyy/mm/dd")) then%>
			<input name="selYear" style="WIDTH: 40px;  text-align:right" value="" maxlength="4">年
			<select name="selMonth" style="WIDTH: 40px"><option value="0" selected></option>
			<%for i=1 to 12%>
				<option value="<% = right("0" & i,2) %>"><% = i %></option>
			<%next%></select>月
			<select name="selDay" style="WIDTH: 40px"><option value="0" selected></option>
			<%for i=1 to 31%>
				<option value="<% = right("0" & i,2) %>"><% = i %></option>
			<%next%></select>日</div></td>
		<%else%>
			<input name="selYear" style="WIDTH: 40px;  text-align:right" value="<%=left(agstrDefKaishibi,4)%>" maxlength="4">年
			<select name="selMonth" style="WIDTH: 40px"><option value="0"></option>
			<%for i=1 to 12
			if cint(i) = cint(mid(agstrDefKaishibi,6,2)) then%>
					<option selected value="<% = right("0" & i,2) %>"><% = i %></option>
				<%else%>
					<option value="<% = right("0" & i,2) %>"><% = i %></option>
				<%end if
			next%></select>月
			<select name="selDay" style="WIDTH: 40px"><option value="0"></option>
			<%for i=1 to 31
			if cint(i) = cint(right(agstrDefKaishibi,2)) then%>
					<option selected value="<% = right("0" & i,2) %>"><% = i %></option>
				<%else%>
					<option value="<% = right("0" & i,2) %>"><% = i %></option>
				<%end if
			next%></select>日</div></td>
		<%end if%>
<%end if%>
<%if agstrSyokuzaiID = "" then%>
		<td bgcolor="<% = MASTER_TABLE_FIELD %>" height="20px" nowrap align="left">
		<select size="1" name="selShiire_New" style="WIDTH:100%" onchange="csChgSecondListValue(frmKoushin.selGShokuzai_New,frmKoushin.selShiire_New.selectedIndex,null,false,false,valGSyokuzai_New,txtGSyokuzai_New,cntGSyokuzai_New)">
		<% if agstrDefShiireCd_New = "0" or agstrDefShiireCd_New = "" then%>				 
		<%		call csMakeList(agstrShiireTbl_New,0,1,null,false,agintShiireDataCnt+1) %>
		<% else%>
		<%		call csMakeList(agstrShiireTbl_New,0,1,agstrDefShiireCd_New,false,agintShiireDataCnt+1) %>
		<% end if%>
		</select></td>
		<td bgcolor="<% = MASTER_TABLE_FIELD %>" height="20px" nowrap align="left">
		<select size="1" name="selGShokuzai_New" style="WIDTH:100%"></select></td>
<%else%>
		<td bgcolor="<% = MASTER_TABLE_FIELD %>" height="20px" nowrap align="left">
			<% = cfSetSpace(agstrDefShiireNm_New) %></td>
		<td bgcolor="<% = MASTER_TABLE_FIELD %>" height="20px" nowrap align="left">
			<% = cfSetSpace(agstrDefGSyokuzaiNm_New)%></td>
		<input type="hidden" name="selShiire_New"	 value="<%=cfSetSpace(agstrDefShiireCd_New)%>">
		<input type="hidden" name="selGShokuzai_New" value="<%=cfSetSpace(agstrDefGSyokuzaiCd_New)%>">
<%end if%>
</tr>
</table>

<input type="hidden" name="hidPhase">
<input type="hidden" name="hidUpdFlg">
<input type="hidden" name="hidKigyoCd"			value="<% = agstrKigyoCd %>">
<input type="hidden" name="hidSyokuzaiCd"		value="<% = agstrSyokuzaiCd %>">
<input type="hidden" name="hidSyokuzaiID"		value="<% = agstrSyokuzaiID %>">
<INPUT type="hidden" name="hidHyojiKensu"		value="<%=aglngHyoujikensu%>">
<INPUT type="hidden" name="chkSel"				value="<%=agstrSentaku %>">
<INPUT type="hidden" name="hidKensakuHoukou"	value="<%=agintKensakuHoko%>">
<INPUT type="hidden" name="hidRcdNumber"		value=<%= aglngRcdNum %>>
<INPUT type="hidden" name="hidTaishoKbn"		value=<%= aglngKbn %>>
<input type="hidden" name="hidWkCd"				value="<% = agstrDefWkCd %>">



<input type="hidden" name="hidChikuCd">
<input type="hidden" name="hidShiireCd">
<input type="hidden" name="hidShiireCd_N">
<input type="hidden" name="hidGSyokuzaiCd">
<input type="hidden" name="hidGSyokuzaiCd_N">
<input type="hidden" name="hidHonbu">
<input type="hidden" name="hidTenpo">
<input type="hidden" name="hidTKaishi">
<input type="hidden" name="hidNHonbu">
<input type="hidden" name="hidNTenpo">
<input type="hidden" name="hidKaishi">
<input type="hidden" name="hidHonbu_N">
<input type="hidden" name="hidTenpo_N">
<input type="hidden" name="hidTKaishi_N">
<input type="hidden" name="hidNHonbu_N">
<input type="hidden" name="hidNTenpo_N">
<input type="hidden" name="hidChikuNm">
<input type="hidden" name="hidShiireNm">
<input type="hidden" name="hidGSyokuzaiNm">
<input type="hidden" name="hidShiireNm_N">
<input type="hidden" name="hidGSyokuzaiNm_N">
<input type="hidden" name="hidGyoNo">
<% if agstrPhase = "1" then		'修正%>
<input type="hidden" name="selChiku" value="<% = agstrDefWkCd %>">
<%end if%>

</form>
</table>
</td></tr></table>
</body>
<script Language="JavaScript">
<!--

history.forward();	//ブラウザの戻るボタンを無効化

var SyokuzaiID="<%=agstrSyokuzaiID%>";


//更新チェック
function KoushinKaishi(DelFlg){

	if(DelFlg=='0'){
		if (confirm("更新しますか？")==false){
			return false;
		}
		if (ChkKoushin()==false){
			return false;
		}
		document.frmKoushin.hidUpdFlg.value="0";
	}else{
		if (confirm("削除しますか？")==false){
			return false;
		}
		document.frmKoushin.hidUpdFlg.value="1";
	}
	
	document.frmKoushin.hidPhase.value="1";
	document.frmKoushin.submit();
	return true;
}

//更新チェック
function ChkKoushin(){

	if (SyokuzaiID == ""){
		if (document.frmKoushin.selShiire_New.value!=0){
			//仕入先開始日入力ﾁｪｯｸのみ
			if (frmKoushin.selYear.value==""){
				alert("年を入力してください");frmKoushin.selYear.focus();
				return false;}
			if (frmKoushin.selMonth.value=="0"){
				alert("月を入力してください");frmKoushin.selMonth.focus();
				return false;}
			if (frmKoushin.selDay.value=="0"){
				alert("日を入力してください");frmKoushin.selDay.focus();
				return false;}
			if (csChkDate()==false){
				return false;}		
		}else{
			//仕入先開始日入力ﾁｪｯｸ
			if ((frmKoushin.selYear.value!='')||(frmKoushin.selMonth.value!=0)||(frmKoushin.selDay.value!=0)){
				alert("新仕入先を選択してください");document.frmKoushin.selShiire_New.focus();
				return false;
			}	
		}
	}else{
		//仕入先開始日入力ﾁｪｯｸのみ
		if (frmKoushin.selYear.disabled == false){
			if (frmKoushin.selYear.value==""){
				alert("年を入力してください");frmKoushin.selYear.focus();
				return false;}
			if (frmKoushin.selMonth.value=="0"){
				alert("月を入力してください");frmKoushin.selMonth.focus();
				return false;}
			if (frmKoushin.selDay.value=="0"){
				alert("日を入力してください");frmKoushin.selDay.focus();
				return false;}
			if (csChkDate()==false){
				return false;}		
		}
	}

	return true;
}

//日付チェック
function csChkDate(){
<% csChkDate "frmKoushin.selYear","frmKoushin.selMonth","frmKoushin.selDay" %>
return true;
}

-->
</script>
</html>
<%	
End sub
%>

<%
function afGetNewGSyokuzai(apFlg)
'************************************************************************
'*  関数名　　: function afGetNewGSyokuzai() 
'*  版数　　　: 001
'*  機能概要　: 表示データを取得
'*  引数　　　: 無し
'*  戻り値　　: True 成功, False 失敗
'*  備考　　　:
'*  更新履歴　: 2002/07/23 Ver 001 版数を001とする  by 中本
'************************************************************************
'	Dim xStr
	Dim apstrWKArray()
	dim apstrSyokuzaiID
	Dim apGetFlg
	Dim apWKCd
	Dim apShiire

	afGetNewGSyokuzai = false

	if apFlg = 0 then	
		apstrSyokuzaiID = agstrSyokuzaiID
	else
		
		apGetFlg = aglngKbn

		if apGetFlg = 1 then 'M_食材地区単価より食材ID取得
			xStr = "select CASE WHEN M_食材地区単価.新仕入先開始日 <= '" & format(now,"yyyy/mm/dd") & "'" & _
					" THEN M_食材地区単価.新食材ID ELSE M_食材地区単価.旧食材ID END " & _
					" FROM (SELECT * FROM M_食材地区単価 WHERE 企業CD=" & agstrKigyoCd & _
					" AND 企業食材CD='" & agstrSyokuzaiCd & "') as M_食材地区単価" & _
					" LEFT JOIN (SELECT 企業CD,店舗CD,地区CD FROM M_店舗 WHERE 企業CD=" & agstrKigyoCd &_
					" AND 店舗CD=" & agstrDefWkCd & ") as M_店舗" & _
					" ON M_店舗.企業CD=M_食材地区単価.企業CD AND M_店舗.地区CD=M_食材地区単価.地区CD"
		    select case cfGetSearchData(xStr,apstrSyokuzaiID,true)
			case SQL_DATA_NONE
				apGetFlg = 2
			case SQL_NG	'エラー
				call asMsgHTML("処理がタイムアウトになりました","時間をおいて再度実行してください")
				exit function
			end select
		end if

		if apGetFlg = 2 then 'M_企業食材より食材ID取得
			xStr = "select CASE WHEN M_企業食材.新仕入先開始日 <= '" & format(now,"yyyy/mm/dd") & "'" & _
					" THEN M_企業食材.新食材ID ELSE M_企業食材.旧食材ID END " & _
					" FROM M_企業食材 WHERE 企業CD=" & agstrKigyoCd & _
					" AND 企業食材CD='" & agstrSyokuzaiCd & "'"
		    select case cfGetSearchData(xStr,apstrSyokuzaiID,true)
			case SQL_DATA_NONE
				apGetFlg = 3
			case SQL_NG	'エラー
				call asMsgHTML("処理がタイムアウトになりました","時間をおいて再度実行してください")
				exit function
			end select
		end if	
			
		if apGetFlg = 3 then '企業の場合
			call asMsgHTML("企業食材マスタに必要なデータが存在しませんでした","")
			exit function
		end if	
	end if	

	'M_業者企業食材からデータ取得
	xStr = "SELECT M_業者企業食材.業者CD,M_企業仕入先.仕入先略称" & _
		   ",M_業者企業食材.業者食材CD,M_業者企業食材.業者食材名称,M_業者企業食材.取扱開始日 FROM M_業者企業食材" & _
		   " LEFT JOIN M_企業仕入先 ON" & _
		   " M_業者企業食材.企業CD = M_企業仕入先.企業CD AND M_業者企業食材.業者CD = M_企業仕入先.仕入先CD" & _   
		   " WHERE M_業者企業食材.食材ID ='" & apstrSyokuzaiID & "'"
	select case cfMkArraySearchData(xStr,xTemp,apstrWKArray,true)	
	case SQL_DATA_NONE
		call asMsgHTML("業者企業食材マスタに必要なデータが存在しませんでした","")
		exit function
	case SQL_NG
	'エラー
		call asMsgHTML("処理がタイムアウトになりました","時間をおいて再度実行してください")
		exit function
	end select

	if apFlg = 0 and aglngKbn = "1" then '店舗選択時は使用可能仕入先かﾁｪｯｸ
		'M_業者企業食材からデータ取得
		xStr = "SELECT 仕入先CD FROM M_店舗仕入先選択" & _
			   " WHERE 企業CD =" & agstrKigyoCd & _
			   " AND 仕入先CD =" & apstrWKArray(0,0) & _
			   " AND 店舗CD =" & agstrDefWkCd 
				   
		select case cfGetSearchData(xStr,apShiire,true)	
		case SQL_DATA_NONE
			call asMsgHTML("この店舗には設定できない食材です","")
			exit function		
		case SQL_NG
		'エラー
			call asMsgHTML("処理がタイムアウトになりました","時間をおいて再度実行してください")
			exit function
		end select	
	end if

	if apFlg = 0 and agSyokuFlg = 0 then
		agstrDefShiireCd_New	= apstrWKArray(0,0)
		agstrDefShiireNm_New	= apstrWKArray(1,0)
		agstrDefGSyokuzaiCd_New	= apstrWKArray(2,0)
		agstrDefGSyokuzaiNm_New	= apstrWKArray(3,0)
		agstrDefKaishibi		= apstrWKArray(4,0)
	else
		agstrDefShiireCd	= apstrWKArray(0,0)
		agstrDefShiireNm	= apstrWKArray(1,0)
		agstrDefGSyokuzaiCd	= apstrWKArray(2,0)
		agstrDefGSyokuzaiNm	= apstrWKArray(3,0)
	end if
	
	afGetNewGSyokuzai = true
	
End function
%>

<%
function afGetGSyokuzaiNm(apGyosyaCd,apGShokuzaiCd,apGShokuzaiNm)
'************************************************************************
'*  関数名　　: function afGetGSyokuzaiNm() 
'*  版数　　　: 001
'*  機能概要　: 表示データを取得
'*  引数　　　: 無し
'*  戻り値　　: True 成功, False 失敗
'*  備考　　　:
'*  更新履歴　: 2002/07/23 Ver 001 版数を001とする  by 中本
'************************************************************************
'	Dim xStr
	Dim apstrWKArray

	afGetGSyokuzaiNm = false

	'M_業者企業食材からデータ取得
	xStr = "SELECT 業者食材名称 FROM M_業者企業食材" & _
		   " WHERE 企業CD =" & agstrKigyoCd & _
		   " AND 業者CD =" & apGyosyaCd & _
		   " AND 業者食材CD ='" & apGShokuzaiCd & "'" 
		   
    select case cfGetSearchData(xStr,apGShokuzaiNm,true)
	case SQL_DATA_NONE
		call asMsgHTML("業者企業食材マスタに必要なデータが存在しませんでした","")
		exit function
	case SQL_NG
	'エラー
		call asMsgHTML("処理がタイムアウトになりました","時間をおいて再度実行してください")
		exit function
	end select

	afGetGSyokuzaiNm = true

end function
%>

<%
function afChkShiiresaki()
'************************************************************************
'*  関数名　　: function afGetGSyokuzaiNm() 
'*  版数　　　: 001
'*  機能概要　: 表示データを取得
'*  引数　　　: 無し
'*  戻り値　　: True 成功, False 失敗
'*  備考　　　:
'*  更新履歴　: 2002/07/23 Ver 001 版数を001とする  by 中本
'************************************************************************
	Dim apstrWKArray
	Dim apShiire

	afChkShiiresaki = false

	'M_業者企業食材からデータ取得
	xStr = "SELECT 仕入先CD FROM M_店舗仕入先選択" & _
		   " WHERE 企業CD =" & agstrKigyoCd & _
		   " AND 仕入先CD =" & agstrDefShiireCd & _
		   " AND 店舗CD =" & agstrDefWkCd 
		   
    select case cfGetSearchData(xStr,apShiire,true)
	case SQL_DATA_NONE
		agSyokuFlg = 1
		'②新仕入先ｾｯﾄ・・・選択なし
		agstrDefShiireCd_New	= 0
		agstrDefShiireNm_New	= ""
		agstrDefGSyokuzaiCd_New	= 0
		agstrDefGSyokuzaiNm_New	= ""
		agstrDefKaishibi		= ""
	case SQL_NG
	'エラー
		call asMsgHTML("処理がタイムアウトになりました","時間をおいて再度実行してください")
		exit function
	end select

	afChkShiiresaki = true

end function
%>


<%
Sub asMsgHTML(apstrMsg1,apstrMsg2)
'************************************************************************
'*  関数名　　: Sub asMsgHTML() 
'*  版数　　　: 001
'*  機能概要　: メッセージHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/06/04 Ver 001 版数を001とする  by 中本
'************************************************************************

	'HTML作成
	%>
	<BODY onload="">
	<CENTER>
	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
		<tr align="center">
			<td NOWRAP align="center">
			<center>
				<font color="red"><strong><%=apstrMsg1%><BR><%=apstrMsg2%></strong></font>
			</center>
			</td>
		</tr>
	</table>
	</CENTER>
	</BODY>
	</HTML>
	<%
end sub
%>
