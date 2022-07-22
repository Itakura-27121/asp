<%
'************************************************************************
'*  ファイル名  : crwcommon.asp
'*  機能概要    : FDB商品情報登録
'*  備考        :
'*  更新履歴    : 2008/12/18 Ver 8.12.18 新規作成  by 土井
'*              : Rev 22.6.3   No.278 食の安心情報サービス　アレルゲン項目追加対応（s-1128） by 鈴木
'************************************************************************

	Dim agITFDupFlg         'ITFコード・内訳コード重複ﾌﾗｸﾞ(0:重複無し、1:ITFコード重複有り、2:内訳コード重複有り)
	agITFDupFlg = 0     	'ITFコード・内訳コード重複チェックフラグの初期化
%>
<% 
function afGetCatgoryTitle()
'************************************************************************
'*  関数名　　: afGetCatgoryTitle() 
'*  版数　　　: 001
'*  機能概要　: FDBﾏｽﾀｶﾃｺﾞﾘｰﾃﾞｰﾀの取得
'*  引数　　　: なし
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2008/11/20 Rev 8.11.20 新規作成  by 土井
'*			  : 2014/05/08 Rev 14.4.24 食の安心１次対応 (DB項目追加他) by 鶴田
'*			  : 2014/06/26 Rev 14.6.19 食の安心２次対応  by 鶴田
'*            : Rev 19.12.11  No.19_036  食の安心改修(s-971) by 川浪
'************************************************************************
Dim xSql		'SQL
Dim xResult		'検索結果
Dim xTemp		'Temp
Dim xTempAry()	'Temp

	afGetCatgoryTitle = 0	'戻値初期化
	
	xSql = "SELECT ﾏｽﾀ識別CD, ｶﾃｺﾞﾘｰCD, ｶﾃｺﾞﾘｰ名称 "
	xSql = xSql & "FROM M_FDBﾏｽﾀｶﾃｺﾞﾘｰ管理 "
	xSql = xSql & "WHERE ﾏｽﾀ識別CD = " & cint(agMastCtgryId) & " "
	xSql = xSql & "ORDER BY ｶﾃｺﾞﾘｰCD"
	xResult = cfMkArraySearchData(xSql,xTemp,agstrTitle,false)
	select case xResult
	case SQL_NG		  '異常終了
		afGetCatgoryTitle = 99
		call csOutputLogTxt(err.number, "afGetCatgoryTitle(crwcommon.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf020")
		call asDisplayMsg(99)
		exit function	
	case SQL_DATA_NONE 'データ無し
		afGetCatgoryTitle = 1
	case SQL_SUCCESS  '成功
	end select

end function
%>

<%
function afGetSelectCode(ByVal MstCD, ByVal Renban)
'************************************************************************
'*  関数名　　: afGetSelectCode() 
'*  版数　　　: 001
'*  機能概要　: 要素別に閲覧ﾃﾞｰﾀを返す
'*  引数　　　: ﾏｽﾀ識別CD, 項番, 要素名
'*  戻り値　　: InputType
'*  備考　　　:
'*  更新履歴  : 2008/11/20 Rev 8.11.20 新規作成  by 土井
'************************************************************************
Dim xIdx
Dim xSql		'SQL
Dim xResult		'検索結果
Dim xTemp		'Temp
Dim xstrSelectData()

		xSql = "SELECT ｺｰﾄﾞ値 FROM M_FDBﾏｽﾀｺｰﾄﾞﾘｽﾄ "
		xSql = xSql & "WHERE ﾏｽﾀ識別CD = " & MstCD & " AND 項目連番 = " & Renban
		xResult = cfMkArraySearchData(xSql,xTemp,xstrSelectData,false)
		select case xResult
		case SQL_NG, SQL_DATA_NONE
			afGetSelectCode = ""
		case SQL_SUCCESS
			select case cstr(MstCD & Renban)
			case "0174"
				afGetSelectCode = 9
			case else
				afGetSelectCode = xstrSelectData(0, 0)
			end select
		end select
end function
%>

<%
function afGetInputType(ByVal MstCD, ByVal Renban, ByVal Index, ByVal Index2, ByRef xName)
'************************************************************************
'*  関数名      : afGetInputType() 
'*  機能概要    : 要素別にInputTypeを返す
'*  引数        : ByVal MstCD  : ﾏｽﾀ識別CD
'*              : ByVal Renban : 項目連番
'*              : ByVal Index  : 
'*              : ByVal Index2 : 
'*              : ByRef xName  : 要素名
'*  戻り値      : InputType
'*  備考        :
'*  更新履歴    : 2008/11/20 Rev 8.11.20 新規作成  by 土井
'*              : 2014/06/26 Rev 14.6.19 食の安心２次対応  by 鶴田
'*              : Rev19.1.25 No.18_058 食の安心の改善要件(s-902)ﾏｽﾀｺｰﾄﾞﾘｽﾄのｺｰﾄﾞ値に*が含まれる場合のｾﾚｸﾄﾎﾞｯｸｽの表示順修正 by 酒匂
'*              : Rev 19.12.3  No.19_036  食の安心改修(s-971) by 川浪
'*              : Rev 22.1.18  No.266 ASPIT食の安心・FC・その他機能のマルチブラウザ対応（優先度：低）（s-1138） by 吉村
'************************************************************************
Dim xIdx
Dim xSql		'SQL
Dim xResult		'検索結果
Dim xTemp		'Temp
Dim xstrCtgryData()		'対象ﾃﾞｰﾀ
Dim xstrSelectData()	'Selectﾎﾞｯｸｽ表示ﾃﾞｰﾀ
Dim xInputType
Dim xImeMode			'型区分
Dim xMaxLength			'桁数
Dim xSelected			'ｾﾚｸﾄﾎﾞｯｸｽﾁｪｯｸ
Dim xDisabled
Dim xADDIU				'新規追加ﾎﾞﾀﾝ(ITF･内訳)
Dim xLinkNo

	afGetInputType = ""
	'表示項目取得
	xSql = "SELECT 項目名, 必須区分, 要素, 要素名, ﾁｪｯｸ用桁数, ﾁｪｯｸ_必須, "
	xSql = xSql & "ﾁｪｯｸ_数値, ﾁｪｯｸ_日付, ﾁｪｯｸ_半角, ﾁｪｯｸ_全角, ﾁｪｯｸ_小文字, ﾁｪｯｸ_指定文字, "
	xSql = xSql & "ﾁｪｯｸ_改行ｺｰﾄﾞ, JavaScript関数名, 注釈, 注釈_ﾎﾟｯﾌﾟｱｯﾌﾟ, "
	xSql = xSql & "登録ﾃｰﾌﾞﾙ名, 型区分 "
	xSql = xSql & "FROM (SELECT * FROM M_FDBﾏｽﾀ項目名管理 UNION ALL SELECT * FROM M_FDBﾏｽﾀ項目名管理_特定ﾕｰｻﾞ専用) AS M_FDBﾏｽﾀ項目名管理 "
	xSql = xSql & "WHERE ﾏｽﾀ識別CD = " & MstCD & " AND 項目連番 = " & Renban
	xResult = cfMkArraySearchData(xSql,xTemp,xstrCtgryData,false)	
	select case xResult 
	case SQL_NG
		call csOutputLogTxt(err.number, "afGetInputType(crwcommon.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf020")
		call asDisplayMsg(99)
		exit function
	case SQL_DATA_NONE
		exit function
	end select

	'要素名
	xInputType = ""
	xName = ""
	if xstrCtgryData(3,0) <> "" then
		xName = xstrCtgryData(3,0)
	else
		xName = "input" & Renban
	end if

	'更新ﾓｰﾄﾞの場合、ｷｰ項目をDisableに変更
	xDisabled = ""
	if Request("hyojiFlg")="1" and agSinkiFlg<>"1" then
		select case agMastCtgryId
		case 0,2,3
			if Index=0 or Index=1 or Index=2 or Index=3 then
				xDisabled = " disabled"
			end if
		case 1
			if Index=1 or Index=2 or Index=3 or Index=4 then
				xDisabled = " disabled"
			end if
		end select
	end if

	'入力不可項目はDisabledに変更
	select case agMastCtgryId
	case 0
		select case Renban
		case 15, 54, 61, 66, 69, 70, 91, 92, 93, 109, 133, 340, 354, 313
			xDisabled = " disabled"
		end select
	case 1
		select case Renban
		case 8, 86, 87, 92
			xDisabled = " disabled"
		end select		
	case 2
	case 3
		select case Renban
		case 27
			xDisabled = " disabled"
		end select	
	end select
	
	'ﾒｰｶｰﾛｸﾞｲﾝ時の場合ﾒｰｶｰ情報はDisableに変更
	if cstr(SESSION("wk_ComType")) = CON_MAKERKBN or agKanrenUserID<>"" then
		select case agMastCtgryId
		case 0
			select case Renban
			case 1,2,73,74
				xDisabled = " disabled"			
			end select
		case 1
			select case Renban
			case 2,3
				xDisabled = " disabled"			
			end select
		case 2,3
			select case Renban
			case 1,2
				xDisabled = " disabled"			
			end select			
		end select
	end if
	
	'ﾃｷｽﾄﾎﾞｯｸｽを返す
	if xstrCtgryData(2,0) = "0" then
		Dim xValue
		xImeMode = ""
		xValue = " value='" & agstrInputData(Index, Index2) & "'"
		'新規登録の場合、ASPIT使用開始日にｼｽﾃﾑ日付をｾｯﾄ
		if Request("hyojiFlg")="0" and (agstrInputData(Index, Index2)="" or isnull(agstrInputData(Index, Index2))) then
			select case agMastCtgryId
			case 0
				select case Renban
				case 500
					xValue = " value='" & format(now(),"yyyy/mm/dd") & "'"				
				end select
			end select
		end if
		if cstr(SESSION("wk_ComType")) = CON_MAKERKBN or agKanrenUserID<>"" then
			select case agMastCtgryId
			case 0
				select case Renban
				case 2
					xValue = " value='" & agstrMakerCD & "'"				
				case 73
					xValue = " value='" & agstrMakerNM & "'"
				case 74
					xValue = " value='" & agstrMakerNMKana & "'"
				case 75
					if agstrInputData(Index, Index2)="" or isnull(agstrInputData(Index, Index2)) then
						xValue = " value='" & agstrMakerNMRyaku & "'"
					end if	
				case 76
					if agstrInputData(Index, Index2)="" or isnull(agstrInputData(Index, Index2)) then
						xValue = " value='" & agstrMakerNMRyakuKana & "'"
					end if	
				end select
			case 1
				select case Renban
				case 3
					xValue = " value='" & agstrMakerCD & "'"				
				end select
			case 2,3
				select case Renban
				case 2
					xValue = " value='" & agstrMakerCD & "'"				
				end select			
			end select
		end if
		if xstrCtgryData(17,0) = "0" then
			xImeMode = " style='ime-mode:disabled;'"
		end if
		'最大桁数
		if cint(xstrCtgryData(4,0))<>0 then
			xMaxLength = "maxlength=" & cint(xstrCtgryData(4,0)) & " "
		else
			xMaxLength = ""
		end if
		xInputType = xInputType & "<input type=""text"" style=""width:190px"" " & xMaxLength & xImeMode & " id=""" & xName & """ name=""" & xName & """ " & xDisabled & _
						xValue & " onchange='afSetData(this.value," & Index & ");'" & _
						" onblur='afSetData(this.value," & Index & ");' onfocus='afSetData(this.value," & Index & ");'>"
	
	'ｾﾚｸﾄﾎﾞｯｸｽを返す
	elseif xstrCtgryData(2,0) = "1" then
		xSql = "SELECT ｺｰﾄﾞ値, ｺｰﾄﾞ名称 FROM M_FDBﾏｽﾀｺｰﾄﾞﾘｽﾄ "
		xSql = xSql & "WHERE ﾏｽﾀ識別CD = " & MstCD & " AND 項目連番 = " & Renban
        xSql = xSql & " ORDER BY CASE WHEN ｺｰﾄﾞ値 = '*' THEN 1 ELSE 0 END, ｺｰﾄﾞ値"
		xResult = cfMkArraySearchData(xSql,xTemp,xstrSelectData,false)
		select case xResult 
		case SQL_NG
			call csOutputLogTxt(err.number, "afGetInputType(crwcommon.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf020")
			call asDisplayMsg(99)
			exit function
		case SQL_DATA_NONE
			xInputType = xInputType & "<select size=""1"" id=""" & xName & """ name=""" & xName & """ " & xDisabled & "></select>"
		case SQL_SUCCESS
			dim strValue
			strValue = " "
			if cint(xstrCtgryData(1,0))=1 and (isnull(agstrInputData(Index, Index2)) or agstrInputData(Index, Index2)="") then
				strValue = " value='" & xstrSelectData(0,0) & "' "
			end if
			if cstr(SESSION("wk_ComType")) = CON_MAKERKBN or agKanrenUserID<>"" then
				select case agMastCtgryId
				case 0,2,3
					select case Renban
					case 1
						strValue = " value='" & agstrMakerCDkbn & "' "
					end select
				case 1
					select case Renban
					case 2
						strValue = " value='" & agstrMakerCDkbn & "' "
					end select
				end select
			end if
            '消費税区分を判別して消費税率を表示
            select case Renban
			case 90
			xInputType = xInputType & "<select size=""1"" id=""" & xName & """ name=""" & xName & """ " & xDisabled & strValue & _
										" onchange='setZeiritsu(this.value," & Index & ");'>"
            '消費税率以外の表示
		    case else
			xInputType = xInputType & "<select size=""1"" id=""" & xName & """ name=""" & xName & """ " & xDisabled & strValue & _
										" onblur='afSetData(this.value," & Index & ");' onfocus='afSetData(this.value," & Index & ");'>"
	        end select
			'必須でない場合Null行追加
			if cint(xstrCtgryData(1,0))<>1 then
				xInputType = xInputType & "<option></option>"
			end if
			'要素作成
			for xIdx = 0 to ubound(xstrSelectData,2)
				xSelected = ""
				if Not(isnull(agstrInputData(Index, Index2))) or agstrInputData(Index, Index2)<>"" then
					if xstrSelectData(0,xIdx) = cstr(agstrInputData(Index, Index2)) then
						xSelected = " selected"
					end if
				elseif MstCD=0 and Renban=174 and xstrSelectData(0,xIdx)="9" then
					xSelected = " selected"
				end if
				xInputType = xInputType & "<option value=" & xstrSelectData(0,xIdx) & xSelected & ">" & xstrSelectData(1,xIdx) & "</option>"
			next
			xInputType = xInputType & "</select>"	
		end select
	
	'ﾃｷｽﾄﾏﾙﾁﾗｲﾝを返す
	elseif xstrCtgryData(2,0) = "2" then
		xInputType = xInputType & "<textarea cols=""40"" rows=""2"" name=""" & xName & """ id=""" & xName & """" & _
						" value='" & agstrInputData(Index, Index2) & "' onblur='afSetData(this.value," & Index & ");' onfocus='afSetData(this.value," & Index & ");'>" & _
						agstrInputData(Index, Index2) & "</textarea>"
	end if

	'注釈がある場合は追加する
	if xstrCtgryData(14,0)<>"" then
		xInputType = xInputType & "&nbsp;&nbsp;" & xstrCtgryData(14,0)
	end if

  '*******************************************
  '商品情報に対するｲﾚｷﾞｭﾗｰ処理
  '*******************************************
	'JICFSコード標準分類の場合、参照ﾎﾞﾀﾝを追加
	if (MstCD = 0 and Renban = "13") then
		xInputType = xInputType & "&nbsp;&nbsp;<input type='button' value='参照' id='btnReference name=btnReference' " 
		xInputType = xInputType & "style='width:50px;height:20px;background-color:tomato;color:white;' " 
		xInputType = xInputType & "onclick='asjSubWinOpen13(" & Index & ");'>"
	end if
	
	'原産国ｺｰﾄﾞの場合、ｾﾚｸﾄﾎﾞｯｸｽを追加する
	if (MstCD = 0 and (Renban = "313" or Renban = "61")) then
		xSql = "SELECT ｺｰﾄﾞ値, ｺｰﾄﾞ名称 FROM M_FDBﾏｽﾀｺｰﾄﾞﾘｽﾄ "
		xSql = xSql & "WHERE ﾏｽﾀ識別CD = " & MstCD & " AND 項目連番 = " & Renban
		xSql = xSql & " ORDER BY ｺｰﾄﾞ名称"
		xResult = cfMkArraySearchData(xSql,xTemp,xstrSelectData,false)
		select case xResult 
		case SQL_SUCCESS
			if Renban="313" then
				xInputType = xInputType & "<br>&nbsp;&nbsp;&nbsp;<select size=1 id=select1 name=select_no313 "
			else
				xInputType = xInputType & "<br>&nbsp;&nbsp;&nbsp;<select size=1 id=select2 name=select_no61 "
			end if
			xInputType = xInputType & "onchange='setGensankokuCD(this.options[this.selectedIndex].value,this.options[this.selectedIndex].text," & Renban & ");'>"
			'必須でない場合Null行追加
			if cint(xstrCtgryData(1,0))<>1 then
				xInputType = xInputType & "<option></option>"
			end if
			'要素作成
			for xIdx = 0 to ubound(xstrSelectData,2)
				xSelected = ""
				if Not(isnull(agstrInputData(Index, Index2))) or agstrInputData(Index, Index2)<>"" then
					if xstrSelectData(0,xIdx) = cstr(agstrInputData(Index, Index2)) then
						xSelected = " selected"
					end if
				end if				
				xInputType = xInputType & "<option value=" & xstrSelectData(0,xIdx) & xSelected & ">" & xstrSelectData(1,xIdx) & "</option>"
			next
			xInputType = xInputType & "</select>"	
		end select		
	end if

	
	xADDIU = 0
	if Request("hidAddIUCode")<>"" then
		xADDIU = 1
	end if
  '*******************************************
  'ITF情報に対するｲﾚｷﾞｭﾗｰ処理
  '*******************************************
	'ITFｺｰﾄﾞの場合、ﾘﾝｸ情報を追加する
	if (MstCD = 1 and Renban = "1") then
		if Request("hyojiFlg")<>"2" then
			xInputType = xInputType & "&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;<input type='button' name='ITFAdd' id='ITFAdd' value='ITF･新規追加' "
			xInputType = xInputType & "style='width:90px;height:20px;background-color:tomato;color:white;' " 
			xInputType = xInputType & "onclick='if (afInputChk()) {asITFAddBtnClk();}'>"
' 2014/06/26 食の安心二次対応 Add Start
			xInputType = xInputType & "<input type='button' name='ITFAdd' id='ITFDel' value='表示ITF削除' "
			xInputType = xInputType & "style='width:90px;height:20px;background-color:tomato;color:white;' " 
			xInputType = xInputType & "onclick='if (afAskDelRec()) {asITFDelBtnClk();}'>"
'			xInputType = xInputType & "onclick='if (afInputChk()) {if (afAskDelRec()) {asITFDelBtnClk();}}'>"
' 2014/06/26 食の安心二次対応 Add End
		end if
		xLinkNo = 1
		for xIdx=0 to ubound(agstrInputData,2)
			if xIdx <> Index2 then
				if CLng(xLinkNo mod 9) = 1 then 'CDが9個で改行
					xInputType = xInputType & "<br>"
				end if
				xInputType = xInputType & "&nbsp;&nbsp;&nbsp;&nbsp;<a href='javascript:if (afInputChk(0,9,0)) {asLinkBtnClk(" & xIdx-xADDIU & ");}'>" & right(agstrInputData(0,xIdx),4) & "</a>"
				xLinkNo = xLinkNo + 1
			end if
		next
		for xIdx=0 to ubound(agstrInputData,2)
			if xIdx = Index2 then
				xInputType = xInputType & "<input type='hidden' name='OLDITFCD' id='OLDITFCD' value='" & agstrInputData(0,xIdx) & "'>"
			end if
		next
	end if
	
  '*******************************************
  '内訳情報に対するｲﾚｷﾞｭﾗｰ処理
  '*******************************************
	'内訳商品ﾒｰｶｰﾌﾟﾗｲﾍﾞｰﾄｺｰﾄﾞの場合、ﾘﾝｸ情報を追加する
	if (MstCD = 2 and Renban = "5") then
		if Request("HyojiFlg")<>"2" then
' 2014/06/26 食の安心二次対応 UPD Start
'			xInputType = xInputType & "&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;<input type='button' name='ITFAdd' id='ITFAdd' value='内訳･新規追加' "
			xInputType = xInputType & "&nbsp;&nbsp;<input type='button' name='ITFAdd' id='ITFAdd' value='内訳･新規追加' "
' 2014/06/26 食の安心二次対応 UPD End
			xInputType = xInputType & "style='width:100px;height:20px;background-color:tomato;color:white;' " 
			xInputType = xInputType & "onclick='if (afInputChk()) {asUtiwakeAddBtnClk();}'>"
' 2014/06/26 食の安心二次対応 Add Start
			xInputType = xInputType & "<input type='button' name='ITFAdd' id='ITFDel' value='表示内訳削除' "
			xInputType = xInputType & "style='width:100px;height:20px;background-color:tomato;color:white;' " 
			xInputType = xInputType & "onclick='if (afAskDelRec()) {asUtiwakeDelBtnClk();}'>"
'			xInputType = xInputType & "onclick='if (afInputChk()) {if (afAskDelRec()) {asUtiwakeDelBtnClk();}}'>"
' 2014/06/26 食の安心二次対応 Add End
		end if
		xLinkNo = 1
		for xIdx=0 to ubound(agstrInputData,2)
			if xIdx <> Index2 then
				if CLng(xLinkNo mod 9) = 1 then 'CDが9個で改行
					xInputType = xInputType & "<br>"
				end if
				xInputType = xInputType & "&nbsp;&nbsp;&nbsp;&nbsp;<a href='javascript:if (afInputChk(0,9,0)) {asLinkBtnClk(" & xIdx-xADDIU & ");}'>" & right(agstrInputData(4,xIdx),4) & "</a>"
				xLinkNo = xLinkNo + 1
			end if
		next
		for xIdx=0 to ubound(agstrInputData,2)
			if xIdx = Index2 then
				xInputType = xInputType & "<input type='hidden' name='OLDITFCD' id='OLDITFCD' value='" & agstrInputData(4,xIdx) & "'>"
			end if
		next

	end if

	afGetInputType = xInputType
	
end function
%>


<%
function afGetInspectData(ByVal MstCD, ByVal Renban, ByVal Index, ByVal Index2)
'************************************************************************
'*  関数名　　: afGetInspectData() 
'*  版数　　　: 001
'*  機能概要　: 要素別に閲覧ﾃﾞｰﾀを返す
'*  引数　　　: ﾏｽﾀ識別CD, 項番, 要素名
'*  戻り値　　: InputType
'*  備考　　　:
'*  更新履歴  : 2008/11/20 Rev 8.11.20 新規作成  by 土井
'************************************************************************
Dim xIdx
Dim xSql		'SQL
Dim xResult		'検索結果
Dim xTemp		'Temp
Dim xstrCtgryData()		'対象ﾃﾞｰﾀ
Dim xstrSelectData()	'Selectﾎﾞｯｸｽ表示ﾃﾞｰﾀ
Dim xInputType
Dim xLinkNo

	afGetInspectData = ""
	'表示項目取得
	xSql = "SELECT 項目名, 必須区分, 要素, 要素名, "
	xSql = xSql & "登録ﾃｰﾌﾞﾙ名, 型区分 "
	xSql = xSql & "FROM (SELECT * FROM M_FDBﾏｽﾀ項目名管理 UNION ALL SELECT * FROM M_FDBﾏｽﾀ項目名管理_特定ﾕｰｻﾞ専用) AS M_FDBﾏｽﾀ項目名管理 "
	xSql = xSql & "WHERE ﾏｽﾀ識別CD = " & MstCD & " AND 項目連番 = " & Renban
	xResult = cfMkArraySearchData(xSql,xTemp,xstrCtgryData,false)	
	select case xResult 
	case SQL_NG
		call csOutputLogTxt(err.number, "afGetInspectData(crwcommon.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf020")
		call asDisplayMsg(99)
		exit function
	case SQL_DATA_NONE
		exit function
	end select
	
	'ﾃｷｽﾄﾎﾞｯｸｽ･ﾏﾙﾁﾗｲﾝﾃｷｽﾄの場合、ﾃﾞｰﾀそのままを返す
	if xstrCtgryData(2,0)<>"1" then
		xInputType = agstrInputData(Index, Index2)
			
	'ｾﾚｸﾄﾎﾞｯｸｽの場合、ｶﾃｺﾞﾘ名を返す
	else
		xSql = "SELECT ｺｰﾄﾞ値, ｺｰﾄﾞ名称 FROM M_FDBﾏｽﾀｺｰﾄﾞﾘｽﾄ "
		xSql = xSql & "WHERE ﾏｽﾀ識別CD = " & MstCD & " AND 項目連番 = " & Renban
		xResult = cfMkArraySearchData(xSql,xTemp,xstrSelectData,false)
		select case xResult 
		case SQL_NG
			call csOutputLogTxt(err.number, "afGetInspectData(crwcommon.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf020")
			call asDisplayMsg(99)
			exit function
		case SQL_DATA_NONE
			xInputType = agstrInputData(Index, Index2)
		case SQL_SUCCESS
			'要素作成
			for xIdx = 0 to ubound(xstrSelectData,2)
				if Trim(agstrInputData(Index, Index2))<>"" then
					if cstr(xstrSelectData(0,xIdx)) = cstr(agstrInputData(Index, Index2)) then
						xInputType = xstrSelectData(1,xIdx)
						exit for
					end if
				end if
				xInputType = agstrInputData(Index, Index2)
			next
		end select	
	end if
	
  '*******************************************
  'ITF情報に対するｲﾚｷﾞｭﾗｰ処理
  '*******************************************
	'ITFｺｰﾄﾞの場合、ﾘﾝｸ情報を追加する
	if (MstCD = 1 and Renban = "1") then
		xLinkNo = 1
		for xIdx=0 to ubound(agstrInputData,2)
			if xIdx <> Index2 then
				if CLng(xLinkNo mod 9) = 1 then 'CDが9個で改行
					xInputType = xInputType & "<br>"
				end if
				xInputType = xInputType & "&nbsp;&nbsp;&nbsp;&nbsp;<a href='javascript:frmMeisai.hidLinkNo.value=" & xIdx & ";frmMeisai.submit();" & "' target='_self'>" _
								 & right(agstrInputData(0,xIdx),4) & "</a>"
				xLinkNo = xLinkNo + 1
			end if
		next
	end if

  '*******************************************
  '内訳情報に対するｲﾚｷﾞｭﾗｰ処理
  '*******************************************
	'内訳商品ﾒｰｶｰﾌﾟﾗｲﾍﾞｰﾄｺｰﾄﾞの場合、ﾘﾝｸ情報を追加する
	if (MstCD = 2 and Renban = "5") then
		for xIdx=0 to ubound(agstrInputData,2)
			if xIdx <> Index2 then
				xInputType = xInputType & "&nbsp;&nbsp;&nbsp;&nbsp;<a href='javascript:frmMeisai.hidLinkNo.value=" & xIdx & ";frmMeisai.submit();" & "' target='_self'>" _
								 & right(agstrInputData(4,xIdx),4) & "</a>"

			end if
		next
	end if

	afGetInspectData = xInputType
	
end function
%>

<%
function afGetMakerCdKbn()
'************************************************************************
'*  関数名　　: afGetMakerCdKbn() 
'*  版数　　　: 001
'*  機能概要　: ﾒｰｶｰｺｰﾄﾞ区分を取得
'*  引数　　　: なし
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴  : 2008/11/20 Rev 8.11.20 新規作成  by 土井
'************************************************************************
Dim xSql		'SQL
Dim xResult		'検索結果
Dim xTemp		'Temp

	afGetMakerCdKbn = false
	
	on error resume next
	
	if agblTblFlg = 1 then
		xSql = "SELECT メーカーコード区分 FROM M_FDB商品情報_商品基本他_企業"
		xSql = xSql & " WHERE M_FDB商品情報_商品基本他_企業.企業CD = " & SESSION("Wk_ComCD")
		xSql = xSql & " AND M_FDB商品情報_商品基本他_企業.メーカーコード = '" & Request("makerCd") & "'"
		xSql = xSql & " AND M_FDB商品情報_商品基本他_企業.メーカープライベートコード = '" & Request("makerPrvCd") & "'"
		xSql = xSql & " AND M_FDB商品情報_商品基本他_企業.共通商品コード = '" & Request("cmGoodsCd") & "'"
	else
		xSql = "SELECT メーカーコード区分 FROM M_FDB商品情報_商品基本他"
		xSql = xSql & " WHERE M_FDB商品情報_商品基本他.業者CD = " & Request("gyosyaCd")
		xSql = xSql & " AND M_FDB商品情報_商品基本他.メーカーコード = '" & Request("makerCd") & "'"
		xSql = xSql & " AND M_FDB商品情報_商品基本他.メーカープライベートコード = '" & Request("makerPrvCd") & "'"
		xSql = xSql & " AND M_FDB商品情報_商品基本他.共通商品コード = '" & Request("cmGoodsCd") & "'"
	end if
	
	select case cfGetSearchData(xSql,xTemp,false)
	case SQL_DATA_NONE, SQL_NG
		agstrMakerCDkbn = 1
	case SQL_SUCCESS
		If xTemp = "" or IsNull(xTemp) Then
			agstrMakerCDkbn = 1
		else
			agstrMakerCDkbn = xTemp
		end if
	end select

	afGetMakerCdKbn = false
	
end function
%>

<% 
function afGetWKDataNow()
'************************************************************************
'*  関数名　　: afGetWKDataNow() 
'*  版数　　　: 001
'*  機能概要　: ﾜｰｸﾃｰﾌﾞﾙより現在の登録ﾃﾞｰﾀを取得
'*  引数　　　: なし
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴  : 2008/11/20 Rev 8.11.20 新規作成  by 土井
'*			  : 2010/06/29 Rev 10.6.29 食の安心改善対応（一時保存、複写機能他） by M.Iiduka
'*			  : 2010/08/23 Rev 10.8.23 食の安心改善対応（食材マスタ遷移機能追加他） by M.Iiduka
'************************************************************************
Dim xSql		'SQL
Dim xResult		'検索結果
Dim xTemp		'Temp
Dim xIdx
Dim xIdx2
Dim xValue
Dim xKubun
Dim xCol

	afGetWKDataNow = false		'戻値初期化
	
	'項目取得
	if Not(afGetKomokuName()) then 
		call asDisplayMsg(0)
		exit function
	end if
	
	'ﾜｰｸからﾃﾞｰﾀ取得
	if agMastCtgryId = 0 AND agstrWkTble <> "WM_FDB商品情報_商品基本他" then
		'商品情報で基本以外のﾃｰﾌﾞﾙは表示項目と実ﾃｰﾌﾞﾙの項目が異なるため処理を分ける
		for xIdx = 0 to ubound(agstrCtgryData,2)
			select case xIdx
			case 0
				xSql = "SELECT [" & agstrCtgryData(1,xIdx) & "]"
			case 1,2,3
				xSql = xSql & ", WM_FDB商品情報_商品基本他.[" & agstrCtgryData(1,xIdx)	& "]"				
			case else
				xSql = xSql & ", [" & agstrCtgryData(1,xIdx)	& "]"
			end select	
		next			
	else
		for xIdx = 0 to ubound(agstrCtgryData,2)
			if xIdx = 0 then
				xSql = "SELECT [" & agstrCtgryData(1,xIdx) & "]"	
			else
				xSql = xSql & ", [" & agstrCtgryData(1,xIdx)	& "]"
			end if	
		next
	end if
	if agstrWkTble = "WM_FDB商品情報_商品基本他" then
		xSql = xSql & ", WM_FDB商品情報_商品基本他.[メーカー名（正式メーカー名）]"
		xSql = xSql & ", WM_FDB商品情報_商品基本他.[商品名・長]"
		xSql = xSql & ", WM_FDB商品情報_商品基本他.[メーカー正式商品名（カナ）]"
	end if
	if agMastCtgryId = 0 AND agstrWkTble <> "WM_FDB商品情報_商品基本他" AND agstrWkTble <> "WM_FDB商品情報_表示1" _
	   AND agstrWkTble <> "WM_FDB商品情報_品質詳細" then
		xSql = xSql & " FROM WM_FDB商品情報_商品基本他 LEFT JOIN " & agstrWkTble
		xSql = xSql & " ON (WM_FDB商品情報_商品基本他.メーカーコード = " & agstrWkTble & ".メーカーコード"
		xSql = xSql & " AND WM_FDB商品情報_商品基本他.メーカープライベートコード = " & agstrWkTble & ".メーカープライベートコード"
		xSql = xSql & " AND WM_FDB商品情報_商品基本他.共通商品コード = " & agstrWkTble & ".共通商品コード"
		xSql = xSql & " AND WM_FDB商品情報_商品基本他.業者CD = " & agstrWkTble & ".業者CD"
		xSql = xSql & " AND WM_FDB商品情報_商品基本他.SESSIONID = " & agstrWkTble & ".SESSIONID"
		xSql = xSql & " AND WM_FDB商品情報_商品基本他.作成日時 = " & agstrWkTble & ".作成日時)"
		xSql = xSql & " WHERE WM_FDB商品情報_商品基本他.SESSIONID = '" & Session.SessionID & "'"
		xSql = xSql & " AND WM_FDB商品情報_商品基本他.作成日時 = '" & agstrWkTime & "'"
	elseif agstrWkTble = "WM_FDB商品情報_表示1"	then
		'WM_FDB商品情報_表示1の場合、表示2と混合
		xSql = xSql & " FROM WM_FDB商品情報_商品基本他 LEFT JOIN " & agstrWkTble
		xSql = xSql & " ON (WM_FDB商品情報_商品基本他.メーカーコード = " & agstrWkTble & ".メーカーコード"
		xSql = xSql & " AND WM_FDB商品情報_商品基本他.メーカープライベートコード = " & agstrWkTble & ".メーカープライベートコード"
		xSql = xSql & " AND WM_FDB商品情報_商品基本他.共通商品コード = " & agstrWkTble & ".共通商品コード"
		xSql = xSql & " AND WM_FDB商品情報_商品基本他.業者CD = " & agstrWkTble & ".業者CD"
		xSql = xSql & " AND WM_FDB商品情報_商品基本他.SESSIONID = " & agstrWkTble & ".SESSIONID"
		xSql = xSql & " AND WM_FDB商品情報_商品基本他.作成日時 = " & agstrWkTble & ".作成日時)"
		xSql = xSql & " LEFT JOIN WM_FDB商品情報_表示2"
		xSql = xSql & " ON (WM_FDB商品情報_商品基本他.メーカーコード = WM_FDB商品情報_表示2.メーカーコード"
		xSql = xSql & " AND WM_FDB商品情報_商品基本他.メーカープライベートコード = WM_FDB商品情報_表示2.メーカープライベートコード"
		xSql = xSql & " AND WM_FDB商品情報_商品基本他.共通商品コード = WM_FDB商品情報_表示2.共通商品コード"
		xSql = xSql & " AND WM_FDB商品情報_商品基本他.業者CD = WM_FDB商品情報_表示2.業者CD"
		xSql = xSql & " AND WM_FDB商品情報_商品基本他.SESSIONID = WM_FDB商品情報_表示2.SESSIONID"
		xSql = xSql & " AND WM_FDB商品情報_商品基本他.作成日時 = WM_FDB商品情報_表示2.作成日時)"
		xSql = xSql & " WHERE WM_FDB商品情報_商品基本他.SESSIONID = '" & Session.SessionID & "'"
		xSql = xSql & " AND WM_FDB商品情報_商品基本他.作成日時 = '" & agstrWkTime & "'"
	elseif agstrWkTble = "WM_FDB商品情報_品質詳細"	then
		'WM_FDB商品情報_品質詳細の場合、品質詳細2と混合
		xSql = xSql & " FROM WM_FDB商品情報_商品基本他 LEFT JOIN " & agstrWkTble
		xSql = xSql & " ON (WM_FDB商品情報_商品基本他.メーカーコード = " & agstrWkTble & ".メーカーコード"
		xSql = xSql & " AND WM_FDB商品情報_商品基本他.メーカープライベートコード = " & agstrWkTble & ".メーカープライベートコード"
		xSql = xSql & " AND WM_FDB商品情報_商品基本他.共通商品コード = " & agstrWkTble & ".共通商品コード"
		xSql = xSql & " AND WM_FDB商品情報_商品基本他.業者CD = " & agstrWkTble & ".業者CD"
		xSql = xSql & " AND WM_FDB商品情報_商品基本他.SESSIONID = " & agstrWkTble & ".SESSIONID"
		xSql = xSql & " AND WM_FDB商品情報_商品基本他.作成日時 = " & agstrWkTble & ".作成日時)"
		xSql = xSql & " LEFT JOIN WM_FDB商品情報_品質詳細2"
		xSql = xSql & " ON (WM_FDB商品情報_商品基本他.メーカーコード = WM_FDB商品情報_品質詳細2.メーカーコード"
		xSql = xSql & " AND WM_FDB商品情報_商品基本他.メーカープライベートコード = WM_FDB商品情報_品質詳細2.メーカープライベートコード"
		xSql = xSql & " AND WM_FDB商品情報_商品基本他.共通商品コード = WM_FDB商品情報_品質詳細2.共通商品コード"
		xSql = xSql & " AND WM_FDB商品情報_商品基本他.業者CD = WM_FDB商品情報_品質詳細2.業者CD"
		xSql = xSql & " AND WM_FDB商品情報_商品基本他.SESSIONID = WM_FDB商品情報_品質詳細2.SESSIONID"
		xSql = xSql & " AND WM_FDB商品情報_商品基本他.作成日時 = WM_FDB商品情報_品質詳細2.作成日時)"
		xSql = xSql & " WHERE WM_FDB商品情報_商品基本他.SESSIONID = '" & Session.SessionID & "'"
		xSql = xSql & " AND WM_FDB商品情報_商品基本他.作成日時 = '" & agstrWkTime & "'"
	else
		xSql = xSql & " FROM " & agstrWkTble
		xSql = xSql & " WHERE SESSIONID = '" & Session.SessionID & "'"
		xSql = xSql & " AND 作成日時 = '" & agstrWkTime & "'"
	end if
	
	if agMastCtgryId = 1 then
		xSql = xSql & " ORDER BY ITFコード"
    elseif agMastCtgryId = 2 then
		xSql = xSql & " ORDER BY 内訳商品のメーカープライベートコード"
    elseif agMastCtgryId = 3 then
		xKubun = Request("hidKubun")
		if len(xKubun)=1 then
			xKubun = "0" & xKubun
		end if
		xSql = xSql & " AND 画像区分='G" & xKubun & "'"
		xSql = xSql & " ORDER BY 画像区分"
    end if
    
	agstrTransferMakerName = Request("hidTransferMakerName")
	agstrTransferItemName = Request("hidTransferItemName")
	agstrTransferMakerItemKana = Request("hidTransferMakerItemKana")
			
	xResult = cfMkArraySearchData(xSql,xTemp,agstrInputData,false)
	select case xResult 
	case SQL_NG
		call csOutputLogTxt(err.number, "afGetWKDataNow(crwcommon.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf020")
		call asDisplayMsg(99)
		exit function
	case SQL_DATA_NONE
		Erase agstrInputData
		Redim preserve agstrInputData(ubound(agstrCtgryData,2),0)
		for xIdx = 0 to ubound(agstrCtgryData,2)
			agstrInputData(xIdx, 0) = ""
		next
		
		select case agstrWkTble
		case "WM_FDBITF情報"
			agstrInputData(1, 0) = agstrMakerCDkbn
			agstrInputData(2, 0) = agstrMakerCD
			agstrInputData(3, 0) = agstrMakerPrvCD
			agstrInputData(4, 0) = agstrCmGoodsCd
		case "WM_FDB内訳情報"
			agstrInputData(0, 0) = agstrMakerCDkbn
			agstrInputData(1, 0) = agstrMakerCD
			agstrInputData(2, 0) = agstrMakerPrvCD
			agstrInputData(3, 0) = agstrCmGoodsCd	
		case "WM_FDB画像情報"
			agstrInputData(0, 0) = agstrMakerCDkbn
			agstrInputData(1, 0) = agstrMakerCD
			agstrInputData(2, 0) = agstrMakerPrvCD
			agstrInputData(3, 0) = agstrCmGoodsCd		
		case "WM_FDB商品情報_商品基本他"
			agstrInputData(0, 0) = agstrMakerCDkbn
			agstrInputData(1, 0) = agstrMakerCD
			agstrInputData(2, 0) = agstrMakerPrvCD
			agstrInputData(3, 0) = agstrCmGoodsCd	
			agstrInputData(4, 0) = agstrMakerNM	
		case else
		
		end select
	case SQL_SUCCESS
'		if Request("hidAddIUCode")="ITF" or Request("hidAddIUCode")="UTIWAKE" then
		if (Request("hidAddIUCode")="ITF" or Request("hidAddIUCode")="UTIWAKE") AND agITFDupFlg = 0 then
			xCol = ubound(agstrInputData,2)
			Redim preserve agstrInputData(ubound(agstrCtgryData,2),xCol+1)
			Dim xTmpInputData()
			Redim preserve xTmpInputData(ubound(agstrCtgryData,2),xCol)
			for xIdx=0 to xCol
				for xIdx2=0 to ubound(agstrCtgryData,2)
					xTmpInputData(xIdx2, xIdx) = agstrInputData(xIdx2, xIdx)
				next			
			next			
			for xIdx=0 to xCol
				for xIdx2=0 to ubound(agstrCtgryData,2)
					agstrInputData(xIdx2, xIdx+1) = xTmpInputData(xIdx2, xIdx)
				next			
			next
			for xIdx = 0 to ubound(agstrCtgryData,2)
				agstrInputData(xIdx, 0) = ""
			next
			select case Request("hidAddIUCode")
			case "ITF"
				agstrInputData(1, 0) = agstrMakerCDkbn
				agstrInputData(2, 0) = agstrMakerCD
				agstrInputData(3, 0) = agstrMakerPrvCD
				agstrInputData(4, 0) = agstrCmGoodsCd
			case "UTIWAKE"
				agstrInputData(0, 0) = agstrMakerCDkbn
				agstrInputData(1, 0) = agstrMakerCD
				agstrInputData(2, 0) = agstrMakerPrvCD
				agstrInputData(3, 0) = agstrCmGoodsCd				
			end select
		end if
		if agstrWkTble = "WM_FDB商品情報_商品基本他" then
			agstrTransferMakerName = agstrInputData(ubound(agstrInputData,1)-2,0)
			agstrTransferItemName = agstrInputData(ubound(agstrInputData,1)-1,0)
			agstrTransferMakerItemKana = agstrInputData(ubound(agstrInputData,1),0)
		end if
	end select
	
	afGetWKDataNow = True		'戻値設定
	
end function
%>

<% 
function afGetKomokuName()
'************************************************************************
'*  関数名　　: afGetKomokuName() 
'*  版数　　　: 001
'*  機能概要　: ﾏｽﾀ項目名取得
'*  引数　　　: ｶﾃｺﾞﾘｰCD
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴  : 2008/11/20 Rev 8.11.20 新規作成  by 土井
'************************************************************************
Dim xSql		'SQL
Dim xResult		'検索結果
Dim xTemp		'Temp
Dim xIdx

	afGetKomokuName = false		'戻値初期化
		
	'表示項目取得
	xSql = ""
	xSql = xSql & "SELECT M_FDBﾏｽﾀ項目名管理.項目連番"
	xSql = xSql & "     , M_FDBﾏｽﾀ項目名管理.項目名"
	xSql = xSql & "     , M_FDBﾏｽﾀ項目名管理.要素"
	xSql = xSql & "     , M_FDBﾏｽﾀ項目名管理.要素名"
	xSql = xSql & "     , M_FDBﾏｽﾀ項目名管理.ﾁｪｯｸ用桁数"
	xSql = xSql & "     , M_FDBﾏｽﾀ項目名管理.ﾁｪｯｸ_必須"
	xSql = xSql & "     , M_FDBﾏｽﾀ項目名管理.ﾁｪｯｸ_数値"
	xSql = xSql & "     , M_FDBﾏｽﾀ項目名管理.ﾁｪｯｸ_日付"
	xSql = xSql & "     , M_FDBﾏｽﾀ項目名管理.ﾁｪｯｸ_半角"
	xSql = xSql & "     , M_FDBﾏｽﾀ項目名管理.ﾁｪｯｸ_全角"
	xSql = xSql & "     , M_FDBﾏｽﾀ項目名管理.ﾁｪｯｸ_小文字"
	xSql = xSql & "     , M_FDBﾏｽﾀ項目名管理.ﾁｪｯｸ_指定文字"
	xSql = xSql & "     , M_FDBﾏｽﾀ項目名管理.ﾁｪｯｸ_改行ｺｰﾄﾞ"
	xSql = xSql & "     , M_FDBﾏｽﾀ項目名管理.JavaScript関数名"
	xSql = xSql & "     , M_FDBﾏｽﾀ項目名管理.注釈"
	xSql = xSql & "     , M_FDBﾏｽﾀ項目名管理.注釈_ﾎﾟｯﾌﾟｱｯﾌﾟ"
	xSql = xSql & "     , M_FDBﾏｽﾀ項目名管理.登録ﾃｰﾌﾞﾙ名"
	xSql = xSql & "     , M_FDBﾏｽﾀ項目名管理.型区分"
	xSql = xSql & "     , M_FDBﾏｽﾀ項目名管理.ｶﾃｺﾞﾘｰCD"
	xSql = xSql & "     , 必須区分"
	xSql = xSql & "  FROM (SELECT *"
	xSql = xSql & "          FROM M_FDBﾏｽﾀ項目名管理 "
	xSql = xSql & "         UNION ALL "
	xSql = xSql & "        SELECT *"
	xSql = xSql & "          FROM M_FDBﾏｽﾀ項目名管理_特定ﾕｰｻﾞ専用 "
	xSql = xSql & "         WHERE EXISTS"
	xSql = xSql & "               (SELECT *"
	xSql = xSql & "                  FROM MNT_FDB特定ﾕｰｻﾞ"
	xSql = xSql & "                 WHERE 利用者区分 = " & CStr(SESSION("wk_ComType"))
	xSql = xSql & "                   AND 企業CD = " & CStr(SESSION("wk_ComCD"))
	xSql = xSql & "               )"
	xSql = xSql & "       ) AS M_FDBﾏｽﾀ項目名管理"
	xSql = xSql & " WHERE M_FDBﾏｽﾀ項目名管理.ﾏｽﾀ識別CD = " & cint(agMastCtgryId) & " "
	xSql = xSql & "   AND M_FDBﾏｽﾀ項目名管理.ｶﾃｺﾞﾘｰCD in (0," & cint(agstrCtgryID) & ") "
	xSql = xSql & "   AND M_FDBﾏｽﾀ項目名管理.表示区分 = 1 "

	xSql = xSql & afGetKomokuWhere

	xSql = xSql & " ORDER BY M_FDBﾏｽﾀ項目名管理.ｶﾃｺﾞﾘｰCD,M_FDBﾏｽﾀ項目名管理.表示順"
    
	xResult = cfMkArraySearchData(xSql,xTemp,agstrCtgryData,false)	
	select case xResult 
	case SQL_NG
		call csOutputLogTxt(err.number, "afGetKomokuName(crwcommon.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf020")
		call asDisplayMsg(99)
		exit function
	case SQL_DATA_NONE
		exit function
	end select
	
	'ﾜｰｸﾃｰﾌﾞﾙ名設定
	for xIdx=0 to ubound(agstrCtgryData,2)
		if cint(agstrCtgryData(18,xIdx)) = cint(agstrCtgryID) then
			agstrWkTble = agstrCtgryData(16,xIdx)
			exit for
		end if
	next
	
	if Request("hyojiFlg")<>"2" and left(agstrWkTble,1)<>"W" then
		agstrWkTble = "W" & agstrWkTble
	end if
			
	afGetKomokuName = True		'戻値設定
	
end function
%>

<%
function afGetKomokuWhere()
'************************************************************************
'*  関数名　　: afGetKomokuWhere() 
'*  版数　　　: 001
'*  機能概要　: ﾏｽﾀ項目名取得SQL-Where部分
'*  戻り値　　: Where文
'*  備考　　　:
'*  更新履歴  : 2010/07/03 Rev 10.6.29 新規作成  by M.Iiduka
'************************************************************************
Dim xIdx
Dim xSqlWhere
Dim xSentaku
Dim xSentakuSql

	afGetKomokuWhere = ""
	
	'ﾁｪｯｸﾎﾞｯｸｽ情報を条件に追加
	xSentaku = Split(Request("hidSentaku"),",")
	if Request("hidSentaku")<>"" then
		if xSentaku(0)<>"" then
			'ｶﾃｺﾞﾘｰ選択なし
			if Trim(xSentaku(0))="0" and Trim(xSentaku(1))="0" and Trim(xSentaku(2))="0" and Trim(xSentaku(3))="0" and Trim(xSentaku(4))="0" and Trim(xSentaku(5))="0" then 			
			'いづれか選択あり
			else
				xSentakuSql=""
				xSqlWhere = xSqlWhere & "AND (M_FDBﾏｽﾀ項目名管理.必須区分 = 1 OR "
				if Trim(xSentaku(0))="1" then
					xSentakuSql = "(M_FDBﾏｽﾀ項目名管理.業務用商品_基本=1"
				end if
				if Trim(xSentaku(1))="1" then
					if xSentakuSql="" then
						xSentakuSql = "(M_FDBﾏｽﾀ項目名管理.業務用商品_品質=1"			
					else
						xSentakuSql = xSentakuSql & " OR M_FDBﾏｽﾀ項目名管理.業務用商品_品質=1"
					end if
				end if
				if Trim(xSentaku(2))="1" then
					if xSentakuSql="" then
						xSentakuSql = "(M_FDBﾏｽﾀ項目名管理.家庭用商品_基本=1"			
					else
						xSentakuSql = xSentakuSql & " OR M_FDBﾏｽﾀ項目名管理.家庭用商品_基本=1"
					end if
				end if
				if Trim(xSentaku(3))="1" then
					if xSentakuSql="" then
						xSentakuSql = "(M_FDBﾏｽﾀ項目名管理.家庭用商品_品質=1"			
					else
						xSentakuSql = xSentakuSql & " OR M_FDBﾏｽﾀ項目名管理.家庭用商品_品質=1"
					end if
				end if
				if Trim(xSentaku(4))="1" then
					if xSentakuSql="" then
						xSentakuSql = "(M_FDBﾏｽﾀ項目名管理.酒類_基本=1"			
					else
						xSentakuSql = xSentakuSql & " OR M_FDBﾏｽﾀ項目名管理.酒類_基本=1"
					end if
				end if
				if Trim(xSentaku(5))="1" then '必須項目
					if asSetHissuKoumoku  then
						for xIdx=0 to ubound(agHissuKoumoku)
							if xSentakuSql="" then
								xSentakuSql = "(M_FDBﾏｽﾀ項目名管理.項目連番=" & agHissuKoumoku(xIdx)
							else
								xSentakuSql = xSentakuSql & " OR M_FDBﾏｽﾀ項目名管理.項目連番=" & agHissuKoumoku(xIdx)
							end if
						next
					else
						if xSentakuSql="" then
							xSentakuSql = "(M_FDBﾏｽﾀ項目名管理.項目連番=0 "
						else
							xSentakuSql = xSentakuSql & " OR M_FDBﾏｽﾀ項目名管理.項目連番=0 "
						end if
					end if
				end if
				if Trim(xSentaku(6))="1" then	'ｶﾃｺﾞﾘｰ無し
					if xSentakuSql="" then
						xSqlWhere = xSqlWhere & "(M_FDBﾏｽﾀ項目名管理.業務用商品_基本 = 0 AND M_FDBﾏｽﾀ項目名管理.業務用商品_品質 = 0 AND M_FDBﾏｽﾀ項目名管理.家庭用商品_基本 = 0 "
						xSqlWhere = xSqlWhere & "AND M_FDBﾏｽﾀ項目名管理.家庭用商品_品質 = 0 AND M_FDBﾏｽﾀ項目名管理.酒類_基本 = 0) "					
					else
						xSentakuSql = xSentakuSql & " OR (M_FDBﾏｽﾀ項目名管理.業務用商品_基本 = 0 AND M_FDBﾏｽﾀ項目名管理.業務用商品_品質 = 0 AND M_FDBﾏｽﾀ項目名管理.家庭用商品_基本 = 0 "
						xSentakuSql = xSentakuSql & "AND M_FDBﾏｽﾀ項目名管理.家庭用商品_品質 = 0 AND M_FDBﾏｽﾀ項目名管理.酒類_基本 = 0) "					
					end if
				end if
				if xSentakuSql<>"" then
					xSentakuSql = xSentakuSql & ")"
				end if
				xSqlWhere = xSqlWhere & xSentakuSql & ")"
			end if
		end if
	end if
	
	afGetKomokuWhere = xSqlWhere
	
end function
%>

<%
function afGetHeadColumnCount(ByVal xFlg)
'************************************************************************
'*  関数名　　: afGetHeadColumnCount() 
'*  版数　　　: 001
'*  機能概要　: 明細ヘッダ項目数を取得
'*  引数  　　: xFlg：マスタ識別CD
'*  備考　　　:
'*  更新履歴  : 2010/07/06 Rev 10.6.29 新規作成  by M.Iiduka
'************************************************************************
Dim xSql
Dim xResult		'検索結果
Dim xTemp		'Temp
Dim xData()

	afGetHeadColumnCount = false
			
	xSql = " SELECT COUNT(*) - 1 FROM M_FDBﾏｽﾀ項目名管理 "
	xSql = xSql & "WHERE マスタ識別cd=" & xFlg & " AND ｶﾃｺﾞﾘｰCD = 0 "
	xSql = xSql & afGetKomokuWhere
	
 	xResult = cfMkArraySearchData(xSql,xTemp,xData,false)
	select case xResult
	case SQL_NG		  '異常終了
		call csOutputLogTxt(err.number, "afGetHeadColumnCount(crwcommon.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf020")
		call asDisplayMsg(99)
		exit function
	end select
	
	agstrCtgry0Cnt = xData(0,0)
	
	afGetHeadColumnCount = true
	
end function
%>

<%
function afGetGazoData(ByVal Index)
'************************************************************************
'*  関数名　　: afGetGazoData() 
'*  版数　　　: 001
'*  機能概要　: 画像ﾃﾞｰﾀの取得&表示
'*  引数　　　: なし
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2008/11/20 Rev 8.11.20 新規作成  by 土井
'*  更新履歴　: 2010/12/17 Rev 10.12.17 ﾒｰｶｰなりすまし仕入先ﾛｸﾞｲﾝ時閲覧時に画像がでないバグ修正 by M.Iiduka
'************************************************************************
Dim xSql		'SQL
Dim xResult		'検索結果
Dim xTemp		'Temp
Dim xData()
Dim xStyle
Dim xGyosyaCd
Dim xMakerCd
Dim xMakerPrvCd
Dim xCmGoodsCd

	afGetGazoData = ""
	
	xStyle = " style='width:50px;background-color:tomato;color:white;font-size:10pt;'"
	
	if CStr(Request("hyojiFlg")) = "2" then
		xGyosyaCd = Request("gyosyaCd")
		xMakerCd = Request("makerCd")
		xMakerPrvCd = Request("makerPrvCd") 
		xCmGoodsCd = Request("cmGoodsCd")
	else
		xGyosyaCd = agstrGyosyaCd
		xMakerCd = agstrMakerCd
		xMakerPrvCd = agstrMakerPrvCd
		xCmGoodsCd = agstrCmGoodsCd
	end if
	
	if len(Index)=1 then
		Index = "0" & Index
	end if
	
	select case Index
	case "09"
		if left(agstrWkTble,1) = "W" then
			xSql = "SELECT 製造工程図 FROM WM_FDB商品情報_品質詳細 WHERE SESSIONID='" & Session.SessionID & "' "
			xSql = xSql & "AND 作成日時 = '" & agstrWkTime & "'"
			xSql = xSql & "AND 業者CD=" & xGyosyaCd & ""				
			xSql = xSql & "AND メーカーコード='" & xMakerCd & "' "
			xSql = xSql & "AND メーカープライベートコード='" & xMakerPrvCd & "' "
			xSql = xSql & "AND 共通商品コード='" & xCmGoodsCd & "'"
 		else
 			if agblTblFlg=1 then
 				xSql = "SELECT 製造工程図 FROM M_FDB商品情報_品質詳細_企業 "
 				xSql = xSql & "WHERE 企業CD=" & xGyosyaCd & " "
 			else
				xSql = "SELECT 製造工程図 FROM M_FDB商品情報_品質詳細 "
				xSql = xSql & "WHERE 業者CD=" & xGyosyaCd & " "
			end if
			xSql = xSql & "AND メーカーコード='" & xMakerCd & "' "
			xSql = xSql & "AND メーカープライベートコード='" & xMakerPrvCd & "' "
			xSql = xSql & "AND 共通商品コード='" & xCmGoodsCd & "'"
 		end if	
	case "10"
		if left(agstrWkTble,1) = "W" then
			xSql = "SELECT 品質規格と管理基準 FROM WM_FDB商品情報_品質詳細 WHERE SESSIONID='" & Session.SessionID & "' "
			xSql = xSql & "AND 作成日時 = '" & agstrWkTime & "'"
			xSql = xSql & "AND 業者CD=" & xGyosyaCd
			xSql = xSql & "AND メーカーコード='" & xMakerCd & "' "
			xSql = xSql & "AND メーカープライベートコード='" & xMakerPrvCd & "' "
			xSql = xSql & "AND 共通商品コード='" & xCmGoodsCd & "'"
 		else
			if agblTblFlg=1 then
				xSql = "SELECT 品質規格と管理基準 FROM M_FDB商品情報_品質詳細_企業 "
				xSql = xSql & "WHERE 企業CD=" & xGyosyaCd & " "
			else
				xSql = "SELECT 品質規格と管理基準 FROM M_FDB商品情報_品質詳細 "
				xSql = xSql & "WHERE 業者CD=" & xGyosyaCd & " "
			end if
			xSql = xSql & "AND メーカーコード='" & xMakerCd & "' "
			xSql = xSql & "AND メーカープライベートコード='" & xMakerPrvCd & "' "
			xSql = xSql & "AND 共通商品コード='" & xCmGoodsCd & "'"
 		end if
 	case "99"
 		if left(agstrWkTble,1) = "W" then
 			xSql = "SELECT 添付ファイル FROM WM_FDBASPIT使用期間 "
 			xSql = xSql & " WHERE SESSIONID = '" & Session.SessionID & "' "
 			xSql = xSql & " AND 作成日時 = '" & agstrWkTime & "'"
 			xSql = xSql & " AND 業者CD =" & xGyosyaCd
 			xSql = xSql & " AND メーカーコード = '" & xMakerCd & "'"
 			xSql = xSql & " AND メーカープライベートコード = '" & xMakerPrvCd & "'"
 			xSql = xSql & " AND 共通商品コード = '" & xCmGoodsCd & "'"
 		else
 			if agblTblFlg=1 then
 				xSql = "SELECT 添付ファイル FROM M_FDBASPIT使用期間_企業 "
 				xSql = xSql & " WHERE 企業CD =" & xGyosyaCd
 			else
 				xSql = "SELECT 添付ファイル FROM M_FDBASPIT使用期間 "
 				xSql = xSql & " WHERE 業者CD =" & xGyosyaCd
 			end if
 			xSql = xSql & " AND メーカーコード = '" & xMakerCd & "'"
 			xSql = xSql & " AND メーカープライベートコード = '" & xMakerPrvCd & "'"
 			xSql = xSql & " AND 共通商品コード = '" & xCmGoodsCd & "'"
 		end if
	case else
		if agstrWkTble = "WM_FDB画像情報" then
			xSql = "SELECT 画像ファイル FROM " & agstrWkTble & " WHERE SESSIONID='" & Session.SessionID & "' "
			xSql = xSql & "AND 作成日時 = '" & agstrWkTime & "'"
			xSql = xSql & "AND 業者CD=" & xGyosyaCd & " "
			xSql = xSql & "AND メーカーコード='" & xMakerCd & "' "
			xSql = xSql & "AND メーカープライベートコード='" & xMakerPrvCd & "' "
			xSql = xSql & "AND 共通商品コード='" & xCmGoodsCd & "' "
			xSql = xSql & "AND 画像区分='G" & Index & "'" 
 		else
 			if agblTblFlg=1 then
 				xSql = "SELECT 画像ファイル FROM " & agstrWkTble & "_企業 "
 				xSql = xSql & "WHERE 企業CD=" & xGyosyaCd & " "
 			else
				xSql = "SELECT 画像ファイル FROM " & agstrWkTble & " "
				xSql = xSql & "WHERE 業者CD=" & xGyosyaCd & " "
			end if
			xSql = xSql & "AND メーカーコード='" & xMakerCd & "' "
			xSql = xSql & "AND メーカープライベートコード='" & xMakerPrvCd & "' "
			xSql = xSql & "AND 共通商品コード='" & xCmGoodsCd & "' "
			xSql = xSql & "AND 画像区分='G" & Index & "'"  	
 		end if
 	end select
 	xResult = cfMkArraySearchData(xSql,xTemp,xData,false)
	select case xResult
	case SQL_NG		  '異常終了
		call csOutputLogTxt(err.number, "afGetGazoData(crwcommon.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf020")
		call asDisplayMsg(99)
		exit function
	case SQL_DATA_NONE 'データ無し
		if Request("hyojiFlg")<>"2" then	'新規更新ﾓｰﾄﾞ
			afGetGazoData = "<input type=button name=btnGT" & Index & " value='登録'" & xStyle & " onclick='asGazoToroku(" & Index & ");'>"
		else
			afGetGazoData = "&nbsp;"
		end if
	case SQL_SUCCESS  '成功
		if Request("hyojiFlg")<>"2" then	'新規更新ﾓｰﾄﾞ
			if isnull(xData(0, 0)) then			
			else
				select case Index
				case "09", "10","99"
					afGetGazoData = "<IMG SRC='images/tmp.gif'>"
					afGetGazoData = afGetGazoData & "<br><input type=button name=btnGDL " & Index & " value='D/L'" & xStyle & " onclick='asFileDL(" & Index & ");'>"
				case else
					afGetGazoData = "<IMG SRC='fileout.asp?hidHyojiFlg=" & Request("hyojiFlg") & "&hidWkTime=" & agstrWkTime & "&hidKUBUN=" & Index & "&hidJishaKUBUN=" & agJishaKubun & "&gyosyaCd=" & xGyosyaCd & "&wkMakerCd=" & xMakerCd & "&wkMakerPrvCd=" & xMakerPrvCd & "&wkCmGoodsCd=" &xCmGoodsCd &"' "
					afGetGazoData = afGetGazoData & "onclick='asGazoPopup(" & index & ", " & Request("hyojiFlg") & "," & xGyosyaCd &" ,"""& xMakerCd &""", """& xMakerPrvCd &""", """ & xCmGoodsCd &""", """& agKanrenUserID &""", """& agstrWkTime &""" ," & agblTblFlg & ")'"
					afGetGazoData = afGetGazoData & " onload='if(this.height>=this.width){this.style.height=""65px""}else{this.style.width=""100px""}' style='cursor:pointer'><br>"
				end select 
			end if
			select case Index
			
			case "09", "10","99"
				if isnull(xData(0, 0)) then
					afGetGazoData = "<input type=button name=btnGT" & Index & " value='登録'" & xStyle & " onclick='asGazoToroku(" & Index & ");'>"
				else
					afGetGazoData = afGetGazoData & "<br><input type=button name=btnGH" & Index & " value='編集'" & xStyle & " onclick='asGazoToroku(" & Index & ");'>"
					afGetGazoData = afGetGazoData & "&nbsp;"
					afGetGazoData = afGetGazoData & "<input type=button name=btnGS" & Index & " value='削除'" & xStyle & " onclick='asGazoDelete(" & Index & ");'>"
				end if
			case else
				afGetGazoData = afGetGazoData & "<br><input type=button name=btnGH" & Index & " value='編集'" & xStyle & " onclick='asGazoToroku(" & Index & ");'>"
				afGetGazoData = afGetGazoData & "&nbsp;"
				afGetGazoData = afGetGazoData & "<input type=button name=btnGS" & Index & " value='削除'" & xStyle & " onclick='asGazoDelete(" & Index & ");'>"
			end select
		else	'閲覧ﾓｰﾄﾞ
			select case Index
			case "09", "10","99"
				if isnull(xData(0, 0)) then	
					afGetGazoData = "&nbsp;"
				else
					afGetGazoData = "<IMG SRC='images/tmp.gif'>"
					afGetGazoData = afGetGazoData & "<br><br><input type=button name=btnGDL" & Index & " value='D/L' " & xStyle & " onclick='asFileDL(" & Index & ");'>"
				end if
			case else
				if isnull(xData(0, 0)) then	
				afGetGazoData = afGetGazoData & "&nbsp;<br><input type=button name=btnGK" & Index & " value='確認' " & xStyle & " onclick='asGazoKakunin(" & Index & ");'>"
				else
				afGetGazoData = "<IMG SRC='fileout.asp?hidHyojiFlg=" & Request("hyojiFlg") & "&hidKUBUN=" & Index & "&hidJishaKUBUN=" & agJishaKubun & "&gyosyaCd=" & xGyosyaCd & "&wkMakerCd=" & xMakerCd & "&wkMakerPrvCd=" & xMakerPrvCd & "&wkCmGoodsCd=" & xCmGoodsCd &"' "
				afGetGazoData = afGetGazoData & "onclick='asGazoPopup(" & index & ","& Request("hyojiFlg") &","& xGyosyaCd &" ,"""& xMakerCd &""", """& xMakerPrvCd &""", """ & xCmGoodsCd &""", """& agKanrenUserID &""", """& agstrWkTime &""" ," & agblTblFlg & ")'"
				afGetGazoData = afGetGazoData & " onload='if(this.height>=this.width){this.style.height=""65px""}else{this.style.width=""100px""}' style='cursor:pointer'><br>"
				afGetGazoData = afGetGazoData & "<br><input type=button name=btnGK" & Index & " value='確認' " & xStyle & " onclick='asGazoKakunin(" & Index & ");'>"
				end if
			end select
		end if
	end select

end function
%>

<%
Function afRepeatChk()
'************************************************************************
'*  関数名　　: afRepeatChk() 
'*  版数　　　: 001
'*  機能概要　: データ重複チェック
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2008/11/20 Rev 8.11.20 新規作成  by 土井
'************************************************************************
Dim xSql
Dim xTemp
Dim xResult
Dim xCtgryData	'入力ﾃﾞｰﾀ

	afRepeatChk = 99

	xCtgryData = Split(Request("hidCtgryData"),",")
	
	if Trim(xCtgryData(1))="" then
		afRepeatChk = 0
		exit function
	end if
	
	'新規登録の場合、ﾃﾞｰﾀ重複ﾁｪｯｸを行う
	if agstrHyojiFlg = 0 then
		if agblTblFlg=1 then
			xSql = "SELECT COUNT(企業CD) FROM M_FDB商品情報_商品基本他_企業 "
			xSql = xSql & "WHERE 企業CD=" & agstrGyosyaCd & " "
		else
			xSql = "SELECT COUNT(業者CD) FROM M_FDB商品情報_商品基本他 "
			xSql = xSql & "WHERE 業者CD=" & agstrGyosyaCd & " "
		end if
		xSql = xSql & "AND メーカーコード='" & Trim(xCtgryData(1)) & "' "
		xSql = xSql & "AND メーカープライベートコード='" & Trim(xCtgryData(2)) & "' "
		xSql = xSql & "AND 共通商品コード='" & Trim(xCtgryData(3)) & "'"
		xResult = cfGetSearchData(xSql,xTemp,false)
		select case xResult
		case SQL_NG		  '異常終了
			call csOutputLogTxt(err.number, "afRepeatChk(crwcommon.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf020")
			call asDisplayMsg(99)
			exit function	
		case SQL_SUCCESS  'データ有り
			if xTemp <> 0 then
				afRepeatChk = 1
				agstrMessage = "&nbsp;&nbsp;&nbsp;入力されたキー項目は既に存在するため登録ができません。登録を行う場合はキー項目を変更してください。"
				exit function
			end if
		end select
	end if
	
	afRepeatChk = 0

End Function
%>

<%
Function afUpdate(ByVal apintCtgryCd)
'************************************************************************
'*  関数名　　: afUpdate() 
'*  版数　　　: 001
'*  機能概要　: HTML情報をﾜｰｸﾃｰﾌﾞﾙにUpdate
'*  引数　　　: apintCtgryCd:ｶﾃｺﾞﾘｰCD
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2008/11/20 Rev 8.11.20 新規作成  by 土井
'*			  : 2010/06/29 Rev 10.6.29 食の安心改善対応（一時保存、複写機能他） by M.Iiduka
'*			  : 2014/05/08 Rev 14.4.24 食の安心１次対応 (DB項目追加他) by 鶴田
'************************************************************************
Dim xSql
Dim xTemp
Dim xResult
Dim xCtgryData	'入力ﾃﾞｰﾀ
Dim xWkMakerCdKbn
Dim xWkMakerCd
Dim xWkMakerPrvCd
Dim xWkCmGoodsCd

	afUpdate = false

	on error resume next
	
	'新規登録の場合、SESSIONにｷｰ項目をｾｯﾄ
'2014/05/27 Update Start
'	if (Request("hyojiFlg") = "0" or Request("hyojiFlg") = "" or agSinkiFlg=1) and Request("hidCtgryData")<>"" then
	if (Request("hyojiFlg") = "0" or Request("hyojiFlg") = "" or agSinkiFlg="1") and Request("hidCtgryData")<>"" then
'2014/05/27 Update End
		xCtgryData = Split(Request("hidCtgryData"),",")
		'ｷｰ項目が変更された場合を考慮し、ｷｰ項目のみUpdateする
		select case agstrWkTble
		case "WM_FDBITF情報"
			call afUpdateKey(Trim(xCtgryData(1)),Trim(xCtgryData(2)),Trim(xCtgryData(3)),Trim(xCtgryData(4)))
			xWkMakerCdKbn = Trim(xCtgryData(1))
			xWkMakerCd = Trim(xCtgryData(2))
			xWkMakerPrvCd = Trim(xCtgryData(3))
			xWkCmGoodsCd = Trim(xCtgryData(4))
		case else
			call afUpdateKey(Trim(xCtgryData(0)),Trim(xCtgryData(1)),Trim(xCtgryData(2)),Trim(xCtgryData(3)))
			xWkMakerCdKbn = Trim(xCtgryData(0))
			xWkMakerCd = Trim(xCtgryData(1))
			xWkMakerPrvCd = Trim(xCtgryData(2))
			xWkCmGoodsCd = Trim(xCtgryData(3))
		end select
		if agstrMakerCD <> "" then
			agstrMakerCDkbn = xWkMakerCdKbn
			agstrMakerCD = xWkMakerCd
			agstrMakerPrvCD = xWkMakerPrvCd
			agstrCmGoodsCd = xWkCmGoodsCd
		end if
	end if
	
	'テーブル更新	
	select case agstrWkTble
	case "WM_FDBITF情報"
		if not(asITFUpdate(apintCtgryCd)) then exit function	
	case "WM_FDB内訳情報"
		if not(asUtiwakeUpdate(apintCtgryCd)) then exit function	
	case "WM_FDB画像情報"
		if not(asGazouUpdate(apintCtgryCd)) then exit function
	case "WM_FDB商品情報_品質詳細","WM_FDB商品情報_品質詳細2"
		if Request("fileKbn")="9" or Request("fileKbn")="10" then
			if not(asHinsituSyosaiUpdate()) then exit function
		else
			if not(asShohinUpdate(apintCtgryCd)) then exit function
		end if
	case "WM_FDBASPIT使用期間"
		if Request("fileKbn")="99" then
			if not(asAspitSiyoKikanUpdate()) then exit function
		else
			if not(asShohinUpdate(apintCtgryCd)) then exit function
		end if
	case else
		if not(asShohinUpdate(apintCtgryCd)) then exit function
	end select	
	
	afUpdate = true

End Function
%>

<%
Function afUpdateKey(ByVal pMakerCDKbn,ByVal pMakerCD,ByVal pMakerPrvCD, ByVal pComGoodsCD)
'************************************************************************
'*  関数名　　: afUpdateKey() 
'*  版数　　　: 001
'*  機能概要　: Key項目をUpdate
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2008/11/20 Rev 8.11.20 新規作成  by 土井
'*  　　　　　: 2010/01/18 Rev 10.1.18 外食全企業登録対応  by 池松
'************************************************************************
Dim xSql
Dim xTemp
Dim xResult
Dim xData()
Dim xIdx

	on error resume next
	
	objConn.BeginTrans
	call xDebugLog("crwcommon.asp","afUpdateKey",0,"","","","") '★★★デバッグログ
	
	for xIdx=0 to 15
		if xIdx = 14 and (cstr(SESSION("wk_ComType")) <> CON_MAKERKBN and agKanrenUserID="") then
			exit for
		elseif xIdx = 15 and (cstr(SESSION("wk_ComType")) <> CON_MAKERKBN and agKanrenUserID="") then
			exit for
		end if
		xSql = "SELECT * FROM W" & agTableName(xIdx)
		xSql = xSql & " WHERE SESSIONID='" & Session.SessionID & "'"
		xSql = xSql & " AND 作成日時='" & agstrWkTime & "'"
		xResult = cfMkArraySearchData(xSql,xTemp,xData,false)
		select case xResult
		case SQL_NG			'異常終了
			call csOutputLogTxt(err.number, "afUpdateKey(crwcommon.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf020")
			call asDisplayMsg(99)
			exit function	
		case SQL_DATA_NONE	'データ無し

		case SQL_SUCCESS	'データ有り
			xSql = "UPDATE W" & agTableName(xIdx) & " SET メーカーコード='" & pMakerCD & "', "
			xSql = xSql & "メーカープライベートコード='" & pMakerPrvCD & "', "
			xSql = xSql & "共通商品コード='" & pComGoodsCD & "' "
			select case agTableName(xIdx)
			case "M_FDBITF情報","M_FDB画像情報","M_FDB商品情報_商品基本他","M_FDB内訳情報"
				xSql = xSql & ",メーカーコード区分='" & pMakerCDKbn & "' "
			end select
			xSql = xSql & "WHERE SESSIONID='" & Session.SessionID & "' AND 作成日時='" & agstrWkTime & "'"
			call xDebugLog("crwcommon.asp","afUpdateKey",3,pMakerCD,pMakerPrvCD,pComGoodsCD,xSql) '★★★デバッグログ
			objConn.execute xSql
			if err<>0 then
				objConn.RollbackTrans
				call csOutputLogTxt(err.number, "afUpdateKey(crwcommon.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf020")
				call asDisplayMsg(99)
				call xDebugLog("crwcommon.asp","afUpdateKey",2,pMakerCD,pMakerPrvCD,pComGoodsCD,xSql) '★★★デバッグログ
				exit function
			end if
		end select
	next
	objConn.CommitTrans
	call xDebugLog("crwcommon.asp","afUpdateKey",1,"","","","")

End Function
%>

<%
Function asShohinUpdate(ByVal apintCtgryCd)
'************************************************************************
'*  関数名　　: asShohinUpdate() 
'*  版数　　　: 001
'*  機能概要　: 商品情報をUpdate
'*  引数　　　: apintCtgryCd:ｶﾃｺﾞﾘｰCD
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2008/11/20 Rev 8.11.20 新規作成  by 土井
'*            : Rev 19.12.11  No.19_036  食の安心改修(s-971) by 川浪
'************************************************************************
Dim xSql
Dim xTemp
Dim xResult
Dim xUpdFlg		'0:Insert 1:Update
Dim xCtgryName	'項目名
Dim xCtgryData	'入力ﾃﾞｰﾀ
Dim xKataKubun	'型区分(0：数値　1：文字)
Dim xIdx
Dim xData()
Dim xIdx2
Dim xCtgry0Cnt
Dim xHyoji2Cnt
Dim xRec1
Dim xRec2
Dim xDataBefore()
Dim xDataAfter()

	asShohinUpdate = false

	on error resume next

	xCtgryName = Split(Request("hidCtgryName"),",")
	xCtgryData = Split(Request("hidCtgryData"),",")
	xKataKubun = Split(Request("hidKataKubun"),",")
	
	xSql = "SELECT SESSIONID, 作成日時 FROM " & agstrWkTble
	xSql = xSql & " WHERE SESSIONID='" & Session.SessionID & "'"
	xSql = xSql & " AND 作成日時='" & agstrWkTime & "'"
	xSql = xSql & " AND 業者CD=" & agstrGyosyaCd
	xSql = xSql & " AND メーカーコード='" & Trim(xCtgryData(1)) & "'"
	xSql = xSql & " AND メーカープライベートコード='" & Trim(xCtgryData(2)) & "'"
	xSql = xSql & " AND 共通商品コード='" & Trim(xCtgryData(3)) & "'"
	xResult = cfMkArraySearchData(xSql,xTemp,xData,false)
	select case xResult
	case SQL_NG		  '異常終了
		call csOutputLogTxt(err.number, "asShohinUpdate(crwcommon.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf020")
		call asDisplayMsg(99)
		exit function
	case SQL_DATA_NONE 'データ無し
		'Insert文作成
		xUpdFlg = 0
	case SQL_SUCCESS  '成功
		'Update文作成
		xUpdFlg = 1
	end select

	'ｶﾃｺﾞﾘｰCD=0の件数を取得
	xCtgry0Cnt = -1
	xSql = "SELECT COUNT(項目連番) FROM M_FDBﾏｽﾀ項目名管理 WHERE ﾏｽﾀ識別CD=0 AND ｶﾃｺﾞﾘｰCD=0"
	call cfGetSearchData(xSql, xCtgry0Cnt, false)
	if xCtgry0Cnt <=0 then
		call csOutputLogTxt(err.number, "asShohinUpdate(crwcommon.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf020")
		call asDisplayMsg(99)
		exit function
	end if
	
	xHyoji2Cnt = -1
	if agstrWkTble="WM_FDB商品情報_表示2" then
		'商品情報表示2の項目数を取得
		xSql = "SELECT COUNT(項目連番) FROM M_FDBﾏｽﾀ項目名管理 WHERE ﾏｽﾀ識別CD=0 AND 表示区分=1 AND 登録ﾃｰﾌﾞﾙ名='M_FDB商品情報_表示2'"
		xSql = xSql & afGetKomokuWhere
		call cfGetSearchData(xSql, xHyoji2Cnt, false)
		if xHyoji2Cnt <=0 then
			call csOutputLogTxt(err.number, "asShohinUpdate(crwcommon.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf020")
			call asDisplayMsg(99)
			exit function
		end if
	end if
	
	if agstrWkTble="WM_FDB商品情報_品質詳細2" then
		'商品情報品質詳細の項目数を取得
		xSql = "SELECT COUNT(項目連番) FROM M_FDBﾏｽﾀ項目名管理 WHERE ﾏｽﾀ識別CD=0 AND 表示区分=1 AND 登録ﾃｰﾌﾞﾙ名='M_FDB商品情報_品質詳細2' "
		xSql = xSql & afGetKomokuWhere
		
		call cfGetSearchData(xSql, xHyoji2Cnt, false)
		if xHyoji2Cnt <=0 then
			call csOutputLogTxt(err.number, "asShohinUpdate(crwcommon.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf020")
			call asDisplayMsg(99)
			exit function
		end if
	end if
	
	'Insert文
	if xUpdFlg = 0 then
	
		''' 商品情報基本INSERT時、他の商品情報WKﾃｰﾌﾞﾙのINSERTも行う(key項目のみ)
		if agstrWkTble = "WM_FDB商品情報_商品基本他" then 
			for xIdx = 0 to 10
				if xIdx=10 then xIdx=13
	
				xSql = "INSERT INTO W" & agTableName(xIdx) & "("
				xSql = xSql & "SESSIONID, 作成日時, 業者CD"
				
				if xIdx = 0 then
					'WM_FDB商品情報_商品基本他のINSERT文
					for xIdx2=0 to ubound(xCtgryName)
						xSql = xSql & ", [" & Trim(xCtgryName(xIdx2)) & "]"
					next
					xSql = xSql & ", [登録・更新・削除区分]"
					xSql = xSql & ", ﾕｰｻﾞID, 更新日付) VALUES("
					xSql = xSql & "'" & Session.SessionID & "', '" & agstrWkTime & "', " & agstrGyosyaCd
					
					for xIdx2=0 to ubound(xCtgryData)
						if Trim(xCtgryData(xIdx2))<>"" then
							xSql = xSql & ", '" & Trim(xCtgryData(xIdx2)) & "'"
						else
							if Trim(xKataKubun(xIdx2))=0 then
								xSql = xSql & ", '0'"
							else
								xSql = xSql & ", ''"
							end if
						end if
					next

					xSql = xSql & ", '1'"	
				else
					'WM_FDB商品情報_商品基本他以外のﾃｰﾌﾞﾙ	
					'key項目のみを更新する
					xSql = xSql & ",メーカーコード, メーカープライベートコード,共通商品コード"
					xSql = xSql & ", ﾕｰｻﾞID, 更新日付) VALUES("
					xSql = xSql & "'" & Session.SessionID & "', '" & agstrWkTime & "', " & agstrGyosyaCd & ", "
					xSql = xSql & "'" & Trim(xCtgryData(1)) & "'," & "'" & Trim(xCtgryData(2)) & "'," & "'" & Trim(xCtgryData(3)) & "'"		
				end if
			
				
				'ﾕｰｻﾞID、更新日時
				if agKanrenUserID<>"" then
					xSql = xSql & ", '" & agKanrenUserID & "', '" & agstrWkTime & "')"
				else
					xSql = xSql & ", '" & Session("LogonID") & "', '" & agstrWkTime & "')"
				end if

				'SQL実行
				objConn.execute xSql
				
				call xDebugLog("crwcommon.asp","asShohinUpdate",3,Trim(xCtgryData(1)),Trim(xCtgryData(2)),Trim(xCtgryData(3)),xSql) '★★★デバッグログ
				if err<>0 then
					'objConn.RollbackTrans
					call csOutputLogTxt(err.number, "asShohinUpdate(crwcommon.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf020")
					call asDisplayMsg(99)
					call xDebugLog("crwcommon.asp","asShohinUpdate",2,Trim(xCtgryData(1)),Trim(xCtgryData(2)),Trim(xCtgryData(3)),xSql) '★★★デバッグログ
					exit function
				end if
				
			next
			'objConn.CommitTrans
		' ---- upd-end (Rev 10.1.4) by y.ikematsu ----
		end if
	'Update文
	else
		'基本項目をまず更新
		xSql = "UPDATE WM_FDB商品情報_商品基本他 SET [商品名・長]='" & Trim(xCtgryData(5)) & "' "
		xSql = xSql & ", 更新日付 = '" & agstrWkTime & "'"
		xSql = xSql & " WHERE SESSIONID='" & Session.SessionID & "'"
		xSql = xSql & " AND 作成日時='" & agstrWkTime & "'"
		xSql = xSql & " AND 業者CD=" & agstrGyosyaCd
		xSql = xSql & " AND メーカーコード='" & Trim(xCtgryData(1)) & "'"
		xSql = xSql & " AND メーカープライベートコード='" & Trim(xCtgryData(2)) & "'"
		xSql = xSql & " AND 共通商品コード='" & Trim(xCtgryData(3)) & "'"
		
		objConn.execute xSql
		call xDebugLog("crwcommon.asp","asShohinUpdate",3,Trim(xCtgryData(1)),Trim(xCtgryData(2)),Trim(xCtgryData(3)),xSql) '★★★デバッグログ
		if err<>0 then
			'objConn.RollbackTrans
			call csOutputLogTxt(err.number, "asShohinUpdate(crwcommon.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf020")
			call asDisplayMsg(99)
			call xDebugLog("crwcommon.asp","asShohinUpdate",2,Trim(xCtgryData(1)),Trim(xCtgryData(2)),Trim(xCtgryData(3)),xSql) '★★★デバッグログ
			exit function
		end if
		
		'ｶﾃｺﾞﾘｰCD<>0の場合は別処理
		xSql = "UPDATE " & agstrWkTble
		if agstrWkTble<>"WM_FDB商品情報_商品基本他" AND agstrWkTble<>"WM_FDB商品情報_表示2" AND agstrWkTble<>"WM_FDB商品情報_品質詳細2" then
			for xIdx=xCtgry0Cnt to ubound(xCtgryName)
				if xIdx=xCtgry0Cnt then
					if Trim(xCtgryData(xIdx))<>"" then
						xSql = xSql & " SET [" & Trim(xCtgryName(xIdx)) & "]='" & Trim(xCtgryData(xIdx)) & "'"
					else
						if Trim(xKataKubun(xIdx))=0 then
							xSql = xSql & " SET [" & Trim(xCtgryName(xIdx)) & "]=NULL"
						else
							xSql = xSql & " SET [" & Trim(xCtgryName(xIdx)) & "]=''"
						end if
					end if
				else
					if Trim(xCtgryData(xIdx))<>"" then
						xSql = xSql & ", [" & Trim(xCtgryName(xIdx)) & "]='" & Trim(xCtgryData(xIdx)) & "'"
					else
						if Trim(xKataKubun(xIdx))=0 then
							xSql = xSql & ", [" & Trim(xCtgryName(xIdx)) & "]=NULL"
						else
							xSql = xSql & ", [" & Trim(xCtgryName(xIdx)) & "]=''"
						end if
					end if
				end if
			next
		elseif agstrWkTble="WM_FDB商品情報_表示2" then
			'WM_FDB商品情報_表示2は2ﾃｰﾌﾞﾙに対しての更新なので処理を分ける
			xRec1 = xCtgry0Cnt
			xRec2 = ubound(xCtgryData) - xHyoji2Cnt 
			for xIdx2=1 to 2
				xSql = "UPDATE WM_FDB商品情報_表示" & xIdx2
				for xIdx=xRec1 to xRec2
					if xIdx=xCtgry0Cnt then
						if Trim(xCtgryData(xIdx))<>"" then
							xSql = xSql & " SET [" & Trim(xCtgryName(xIdx)) & "]='" & Trim(xCtgryData(xIdx)) & "'"
						else
							if Trim(xKataKubun(xIdx))=0 then
								xSql = xSql & " SET [" & Trim(xCtgryName(xIdx)) & "]='0'"
							else
								xSql = xSql & " SET [" & Trim(xCtgryName(xIdx)) & "]=''"
							end if
						end if
					else
						if Trim(xCtgryData(xIdx))<>"" then
							xSql = xSql & ", [" & Trim(xCtgryName(xIdx)) & "]='" & Trim(xCtgryData(xIdx)) & "'"
						else
							if Trim(xKataKubun(xIdx))=0 then
								xSql = xSql & ", [" & Trim(xCtgryName(xIdx)) & "]='0'"
							else 
								xSql = xSql & ", [" & Trim(xCtgryName(xIdx)) & "]=''"
							end if
						end if
					end if
				next
				xSql = xSql & ", 更新日付 = '" & agstrWkTime & "'"
				xSql = xSql & " WHERE SESSIONID='" & Session.SessionID & "'"
				xSql = xSql & " AND 作成日時='" & agstrWkTime & "'"
				xSql = xSql & " AND 業者CD=" & agstrGyosyaCd
				xSql = xSql & " AND メーカーコード='" & Trim(xCtgryData(1)) & "'"
				xSql = xSql & " AND メーカープライベートコード='" & Trim(xCtgryData(2)) & "'"
				xSql = xSql & " AND 共通商品コード='" & Trim(xCtgryData(3)) & "'"
				call xDebugLog("crwcommon.asp","asShohinUpdate",3,Trim(xCtgryData(1)),Trim(xCtgryData(2)),Trim(xCtgryData(3)),xSql) '★★★デバッグログ
				objConn.execute xSql
				if err<>0 then
					call csOutputLogTxt(err.number, "asShohinUpdate(crwcommon.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf020")
					call asDisplayMsg(99)
					call xDebugLog("crwcommon.asp","asShohinUpdate",2,Trim(xCtgryData(1)),Trim(xCtgryData(2)),Trim(xCtgryData(3)),xSql) '★★★デバッグログ
					exit function
				end if
				xCtgry0Cnt = xRec2+1
				xRec1 = xRec2+1
				xRec2 = ubound(xCtgryData)		
			next
		elseif agstrWkTble="WM_FDB商品情報_品質詳細2" then
			'WM_FDB商品情報_品質詳細2は2ﾃｰﾌﾞﾙに対しての更新なので処理を分ける
			xRec1 = xCtgry0Cnt
			xRec2 = ubound(xCtgryData) - xHyoji2Cnt 
			for xIdx2=1 to 2
				if xIdx2 = 1 then
					xSql = "UPDATE WM_FDB商品情報_品質詳細"
				else 
					xSql = "UPDATE WM_FDB商品情報_品質詳細" & xIdx2
				end if
				for xIdx=xRec1 to xRec2
					if xIdx=xCtgry0Cnt then
						if Trim(xCtgryData(xIdx))<>"" then
							xSql = xSql & " SET [" & Trim(xCtgryName(xIdx)) & "]='" & Trim(xCtgryData(xIdx)) & "'"
						else
							if Trim(xKataKubun(xIdx))=0 then
								xSql = xSql & " SET [" & Trim(xCtgryName(xIdx)) & "]='0'"
							else
								xSql = xSql & " SET [" & Trim(xCtgryName(xIdx)) & "]=''"
							end if
						end if
					else
						if Trim(xCtgryData(xIdx))<>"" then
							xSql = xSql & ", [" & Trim(xCtgryName(xIdx)) & "]='" & Trim(xCtgryData(xIdx)) & "'"
						else
							if Trim(xKataKubun(xIdx))=0 then
								xSql = xSql & ", [" & Trim(xCtgryName(xIdx)) & "]='0'"
							else 
								xSql = xSql & ", [" & Trim(xCtgryName(xIdx)) & "]=''"
							end if
						end if
					end if
				next
				xSql = xSql & ", 更新日付 = '" & agstrWkTime & "'"
				xSql = xSql & " WHERE SESSIONID='" & Session.SessionID & "'"
				xSql = xSql & " AND 作成日時='" & agstrWkTime & "'"
				xSql = xSql & " AND 業者CD=" & agstrGyosyaCd
				xSql = xSql & " AND メーカーコード='" & Trim(xCtgryData(1)) & "'"
				xSql = xSql & " AND メーカープライベートコード='" & Trim(xCtgryData(2)) & "'"
				xSql = xSql & " AND 共通商品コード='" & Trim(xCtgryData(3)) & "'"
				call xDebugLog("crwcommon.asp","asShohinUpdate",3,Trim(xCtgryData(1)),Trim(xCtgryData(2)),Trim(xCtgryData(3)),xSql) '★★★デバッグログ
				objConn.execute xSql
				if err<>0 then
					call csOutputLogTxt(err.number, "asShohinUpdate(crwcommon.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf020")
					call asDisplayMsg(99)
					call xDebugLog("crwcommon.asp","asShohinUpdate",2,Trim(xCtgryData(1)),Trim(xCtgryData(2)),Trim(xCtgryData(3)),xSql) '★★★デバッグログ
					exit function
				end if
				xCtgry0Cnt = xRec2+1
				xRec1 = xRec2+1
				xRec2 = ubound(xCtgryData)		
			next		
		else
			for xIdx=0 to ubound(xCtgryName)
				if xIdx=0 then
					if Trim(xCtgryData(xIdx))<>"" then
						xSql = xSql & " SET [" & Trim(xCtgryName(xIdx)) & "]='" & Trim(xCtgryData(xIdx)) & "'"
					else 
						xSql = xSql & " SET [" & Trim(xCtgryName(xIdx)) & "]=NULL"
					end if
				else
					if Trim(xCtgryData(xIdx))<>"" then
						xSql = xSql & ", [" & Trim(xCtgryName(xIdx)) & "]='" & Trim(xCtgryData(xIdx)) & "'"
					else
						if Trim(xKataKubun(xIdx))=0 then
							xSql = xSql & ", [" & Trim(xCtgryName(xIdx)) & "]=NULL"
						else				
							xSql = xSql & ", [" & Trim(xCtgryName(xIdx)) & "]=''"
						end if
					end if
				end if
			next
		end if
		if agstrWkTble="WM_FDB商品情報_商品基本他" then
			xSql = xSql & ", [登録･更新･削除区分] = '2'"
		end if
		xSql = xSql & ", 更新日付 = '" & agstrWkTime & "'"
		xSql = xSql & " WHERE SESSIONID='" & Session.SessionID & "'"
		xSql = xSql & " AND 作成日時='" & agstrWkTime & "'"
		xSql = xSql & " AND 業者CD=" & agstrGyosyaCd
		xSql = xSql & " AND メーカーコード='" & Trim(xCtgryData(1)) & "'"
		xSql = xSql & " AND メーカープライベートコード='" & Trim(xCtgryData(2)) & "'"
		xSql = xSql & " AND 共通商品コード='" & Trim(xCtgryData(3)) & "'"
		
		if agstrWkTble<>"WM_FDB商品情報_表示2" and agstrWkTble<>"WM_FDB商品情報_品質詳細2"  then
			call xDebugLog("crwcommon.asp","asShohinUpdate",3,Trim(xCtgryData(1)),Trim(xCtgryData(2)),Trim(xCtgryData(3)),xSql) '★★★デバッグログ
			objConn.execute xSql
			if err<>0 then
				call csOutputLogTxt(err.number, "asShohinUpdate(crwcommon.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf020")
				call asDisplayMsg(99)
				call xDebugLog("crwcommon.asp","asShohinUpdate",2,Trim(xCtgryData(1)),Trim(xCtgryData(2)),Trim(xCtgryData(3)),xSql) '★★★デバッグログ
				exit function
			end if
		end if
	end if
	
	'*ｲﾚｷﾞｭﾗｰ処理
	if xUpdFlg = 0 then
		xSql = "UPDATE WM_FDB商品情報_商品基本他 SET 基本情報の更新日='" & format(now(),"yyyy/mm/dd") & "', "
		xSql = xSql & "新規登録日付='" & format(now(),"yyyy/mm/dd") & "', 最新変更日付='" & format(now(),"yyyy/mm/dd") & "' "
		if cstr(SESSION("wk_ComType")) = CON_MAKERKBN or agKanrenUserID<>"" then
			xSql = xSql & ", [メーカー名（正式メーカーカナ名）]='" & agstrMakerNMKana & "' "
			xSql = xSql & ", [商品名－短縮メーカー名]='" & agstrMakerNMRyaku & "' "
			xSql = xSql & ", [商品カナ名－短縮メーカー名]='" & agstrMakerNMRyakuKana & "' "
		end if
		xSql = xSql & " WHERE SESSIONID='" & Session.SessionID & "'"
		xSql = xSql & " AND 作成日時='" & agstrWkTime & "'"
		xSql = xSql & " AND 業者CD=" & agstrGyosyaCd
		xSql = xSql & " AND メーカーコード='" & Trim(xCtgryData(1)) & "'"
		xSql = xSql & " AND メーカープライベートコード='" & Trim(xCtgryData(2)) & "'"
		xSql = xSql & " AND 共通商品コード='" & Trim(xCtgryData(3)) & "'"
		call xDebugLog("crwcommon.asp","asShohinUpdate",3,Trim(xCtgryData(1)),Trim(xCtgryData(2)),Trim(xCtgryData(3)),xSql) '★★★デバッグログ
		objConn.execute xSql
		if err<>0 then
			call csOutputLogTxt(err.number, "asShohinUpdate(crwcommon.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf020")
			call xDebugLog("crwcommon.asp","asShohinUpdate",2,Trim(xCtgryData(1)),Trim(xCtgryData(2)),Trim(xCtgryData(3)),xSql) '★★★デバッグログ
			call asDisplayMsg(99)
			exit function
		end if
	else		
		'最新変更日付の更新
		xSql = "UPDATE WM_FDB商品情報_商品基本他 SET 最新変更日付='" & format(now(),"yyyy/mm/dd") & "' "
		if cstr(SESSION("wk_ComType")) = CON_MAKERKBN or agKanrenUserID<>"" then
			xSql = xSql & ", [メーカー名（正式メーカーカナ名）]='" & agstrMakerNMKana & "' "
		end if
		xSql = xSql & " WHERE SESSIONID='" & Session.SessionID & "'"
		xSql = xSql & " AND 作成日時='" & agstrWkTime & "'"
		xSql = xSql & " AND 業者CD=" & agstrGyosyaCd
		xSql = xSql & " AND メーカーコード='" & Trim(xCtgryData(1)) & "'"
		xSql = xSql & " AND メーカープライベートコード='" & Trim(xCtgryData(2)) & "'"
		xSql = xSql & " AND 共通商品コード='" & Trim(xCtgryData(3)) & "'"
		call xDebugLog("crwcommon.asp","asShohinUpdate",3,Trim(xCtgryData(1)),Trim(xCtgryData(2)),Trim(xCtgryData(3)),xSql) '★★★デバッグログ
		objConn.execute xSql
		if err<>0 then
			call csOutputLogTxt(err.number, "asShohinUpdate(crwcommon.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf020")
			call asDisplayMsg(99)
			call xDebugLog("crwcommon.asp","asShohinUpdate",2,Trim(xCtgryData(1)),Trim(xCtgryData(2)),Trim(xCtgryData(3)),xSql) '★★★デバッグログ
			exit function
		end if
	end if
	
	'品質詳細「品質系・栄養情報の更新日」
	xSql = "UPDATE WM_FDB商品情報_価格他 SET [納価・条件情報の更新日]='" & format(now(),"yyyy/mm/dd") & "' "
	xSql = xSql & " WHERE SESSIONID='" & Session.SessionID & "'"
	xSql = xSql & " AND 作成日時='" & agstrWkTime & "'"
	xSql = xSql & " AND 業者CD=" & agstrGyosyaCd
	xSql = xSql & " AND メーカーコード='" & Trim(xCtgryData(1)) & "'"
	xSql = xSql & " AND メーカープライベートコード='" & Trim(xCtgryData(2)) & "'"
	xSql = xSql & " AND 共通商品コード='" & Trim(xCtgryData(3)) & "'"		
	call xDebugLog("crwcommon.asp","asShohinUpdate",3,Trim(xCtgryData(1)),Trim(xCtgryData(2)),Trim(xCtgryData(3)),xSql) '★★★デバッグログ
	objConn.execute xSql
	if err<>0 then
		call csOutputLogTxt(err.number, "asShohinUpdate(crwcommon.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf020")
		call asDisplayMsg(99)
		call xDebugLog("crwcommon.asp","asShohinUpdate",2,Trim(xCtgryData(1)),Trim(xCtgryData(2)),Trim(xCtgryData(3)),xSql) '★★★デバッグログ
		exit function
	end if
		
	'品質詳細「品質系・栄養情報の更新日」
	xSql = "UPDATE WM_FDB商品情報_品質詳細 SET  [品質系・栄養情報の更新日]='" & format(now(),"yyyy/mm/dd") & "' "
	xSql = xSql & " WHERE SESSIONID='" & Session.SessionID & "'"
	xSql = xSql & " AND 作成日時='" & agstrWkTime & "'"
	xSql = xSql & " AND 業者CD=" & agstrGyosyaCd
	xSql = xSql & " AND メーカーコード='" & Trim(xCtgryData(1)) & "'"
	xSql = xSql & " AND メーカープライベートコード='" & Trim(xCtgryData(2)) & "'"
	xSql = xSql & " AND 共通商品コード='" & Trim(xCtgryData(3)) & "'"
	call xDebugLog("crwcommon.asp","asShohinUpdate",3,Trim(xCtgryData(1)),Trim(xCtgryData(2)),Trim(xCtgryData(3)),xSql) '★★★デバッグログ
	objConn.execute xSql
	if err<>0 then
		call csOutputLogTxt(err.number, "asShohinUpdate(crwcommon.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf020")
		call asDisplayMsg(99)
		call xDebugLog("crwcommon.asp","asShohinUpdate",2,Trim(xCtgryData(1)),Trim(xCtgryData(2)),Trim(xCtgryData(3)),xSql) '★★★デバッグログ
		exit function
	end if	

	'推奨以下のアレルギー物質確認実施(アレルゲンT)自動更新
	call afUpdateAllergenTable(Trim(xCtgryData(1)), Trim(xCtgryData(2)), Trim(xCtgryData(3)))
	
	'単品(個装)入数の自動更新
	'[単品（個装）・集合包装識別区分]=1,4の場合、[単品（個装）入数]=1 ※"4"の場合は入力がないこと
	xSql = "UPDATE WM_FDB商品情報_商品基本他 "
	xSql = xSql & " SET [単品（個装）入数] = 1 "
	xSql = xSql & " WHERE SESSIONID='" & Session.SessionID & "'"
	xSql = xSql & " AND 作成日時='" & agstrWkTime & "'"
	xSql = xSql & " AND 業者CD=" & agstrGyosyaCd
	xSql = xSql & " AND メーカーコード='" & Trim(xCtgryData(1)) & "'"
	xSql = xSql & " AND メーカープライベートコード='" & Trim(xCtgryData(2)) & "'"
	xSql = xSql & " AND 共通商品コード='" & Trim(xCtgryData(3)) & "'"
	xSql = xSql & " AND [単品（個装）・集合包装識別区分] in (1,4) "
	call xDebugLog("crwcommon.asp","asShohinUpdate",3,Trim(xCtgryData(1)),Trim(xCtgryData(2)),Trim(xCtgryData(3)),xSql) '★★★デバッグログ
	objConn.execute xSql
	if err<>0 then
		call csOutputLogTxt(err.number, "asShohinUpdate(crwcommon.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf020")
		call asDisplayMsg(99)
		call xDebugLog("crwcommon.asp","asShohinUpdate",2,Trim(xCtgryData(1)),Trim(xCtgryData(2)),Trim(xCtgryData(3)),xSql) '★★★デバッグログ
		exit function
	end if
	
	'メーカー希望小売価格区分自動更新
	'「メーカー希望小売価格」が「0（ゼロ）」の場合、「00：オープン」を自動セットします。
	'「メーカー希望小売価格」が「1」以上の場合、「01：メーカー希望小売価格」を自動セットします。
	xSql = "UPDATE WM_FDB商品情報_価格他 "
	xSql = xSql & " SET メーカー希望小売価格区分 = "
	xSql = xSql & " CASE WHEN isnumeric(メーカー希望小売価格) = 1 THEN (CASE WHEN メーカー希望小売価格 = 0 THEN '00' ELSE '01' END) ELSE '' END "
	xSql = xSql & " WHERE SESSIONID='" & Session.SessionID & "'"
	xSql = xSql & " AND 作成日時='" & agstrWkTime & "'"
	xSql = xSql & " AND 業者CD=" & agstrGyosyaCd
	xSql = xSql & " AND メーカーコード='" & Trim(xCtgryData(1)) & "'"
	xSql = xSql & " AND メーカープライベートコード='" & Trim(xCtgryData(2)) & "'"
	xSql = xSql & " AND 共通商品コード='" & Trim(xCtgryData(3)) & "'"
	call xDebugLog("crwcommon.asp","asShohinUpdate",3,Trim(xCtgryData(1)),Trim(xCtgryData(2)),Trim(xCtgryData(3)),xSql) '★★★デバッグログ
	objConn.execute xSql
	if err<>0 then
		call csOutputLogTxt(err.number, "asShohinUpdate(crwcommon.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf020")
		call asDisplayMsg(99)
		call xDebugLog("crwcommon.asp","asShohinUpdate",2,Trim(xCtgryData(1)),Trim(xCtgryData(2)),Trim(xCtgryData(3)),xSql) '★★★デバッグログ
		exit function
	end if

    '消費税率自動更新
	'「消費税区分が」が「「非課税」0（ゼロ）」の場合、「0：（ゼロ）」「3」の場合、「標準税率」を自動セットします。
	'「消費税区分が」が「5」の場合、「軽減税率」「その他」の場合、「空白」を自動セットします。
	xSql = "UPDATE WM_FDB商品情報_価格他 "
	xSql = xSql & " SET 消費税率 = "
	xSql = xSql & " CASE WHEN 消費税区分 = 2 THEN '0' WHEN 消費税区分 =3  THEN '"& Request("hidHyoujyunzeiritsu") &"' WHEN 消費税区分 =5  THEN '"& Request("hidKeigenzeiritsu") &"' ELSE NULL END "
	xSql = xSql & " WHERE SESSIONID='" & Session.SessionID & "'"
	xSql = xSql & " AND 作成日時='" & agstrWkTime & "'"
	xSql = xSql & " AND 業者CD=" & agstrGyosyaCd
	xSql = xSql & " AND メーカーコード='" & Trim(xCtgryData(1)) & "'"
	xSql = xSql & " AND メーカープライベートコード='" & Trim(xCtgryData(2)) & "'"
	xSql = xSql & " AND 共通商品コード='" & Trim(xCtgryData(3)) & "'"
	call xDebugLog("crwcommon.asp","asShohinUpdate",3,Trim(xCtgryData(1)),Trim(xCtgryData(2)),Trim(xCtgryData(3)),xSql) '★★★デバッグログ
	objConn.execute xSql
	if err<>0 then
		call csOutputLogTxt(err.number, "asShohinUpdate(crwcommon.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf020")
		call asDisplayMsg(99)
		call xDebugLog("crwcommon.asp","asShohinUpdate",2,Trim(xCtgryData(1)),Trim(xCtgryData(2)),Trim(xCtgryData(3)),xSql) '★★★デバッグログ
		exit function
	end if

	
	'調理方法有無区分自動更新
	'「揚げる」～「希釈」の調理方法の該当状況を自動セット
	xSql = "UPDATE WM_FDB商品情報_価格他 "
	xSql = xSql & " SET 調理方法有無区分 = "
	xSql = xSql & " CASE WHEN 揚げる = 1 OR 電子レンジ = 1 OR フライパン = 1 OR 揚げる = 1 OR "
	xSql = xSql & " コンベクションオーブン = 1 OR 湯煎 = 1 OR 蒸す = 1 OR 煮る = 1 OR オーブントースター = 1 OR "
	xSql = xSql & " 自然解凍 = 1 OR 流水解凍 = 1 OR 冷蔵庫解凍 = 1 OR 希釈 = 1 THEN 1 ELSE 0 END "
	xSql = xSql & " WHERE SESSIONID='" & Session.SessionID & "'"
	xSql = xSql & " AND 作成日時='" & agstrWkTime & "'"
	xSql = xSql & " AND 業者CD=" & agstrGyosyaCd
	xSql = xSql & " AND メーカーコード='" & Trim(xCtgryData(1)) & "'"
	xSql = xSql & " AND メーカープライベートコード='" & Trim(xCtgryData(2)) & "'"
	xSql = xSql & " AND 共通商品コード='" & Trim(xCtgryData(3)) & "'"
	call xDebugLog("crwcommon.asp","asShohinUpdate",3,Trim(xCtgryData(1)),Trim(xCtgryData(2)),Trim(xCtgryData(3)),xSql) '★★★デバッグログ
	objConn.execute xSql
	if err<>0 then
		call csOutputLogTxt(err.number, "asShohinUpdate(crwcommon.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf020")
		call asDisplayMsg(99)
		call xDebugLog("crwcommon.asp","asShohinUpdate",2,Trim(xCtgryData(1)),Trim(xCtgryData(2)),Trim(xCtgryData(3)),xSql) '★★★デバッグログ
		exit function
	end if
	
	asShohinUpdate = true

End Function
%>

<%
Function asITFUpdate(ByVal apintCtgryCd)
'************************************************************************
'*  関数名　　: asITFUpdate() 
'*  版数　　　: 001
'*  機能概要　: ITF情報をUpdate
'*  引数　　　: apintCtgryCd:ｶﾃｺﾞﾘｰCD
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2008/11/20 Rev 8.11.20 新規作成  by 土井
'*			  : 2010/06/29 Rev 10.6.29 食の安心改善対応（見直し他） by M.Iiduka
'*			  : 2014/06/26 Rev 14.6.19 食の安心２次対応  by 鶴田
'*			  : 2014/09/11 Rev 14.9.11 食の安心３次対応  by 西野
'************************************************************************
Dim xSql
Dim xTemp
Dim xResult
Dim xUpdFlg		'0:Insert 1:Update
Dim xCtgryName	'項目名
Dim xCtgryData	'入力ﾃﾞｰﾀ
Dim xKataKubun	'型区分(0：数値　1：文字)
Dim xIdx
Dim xData()
Dim xOldCode

	asITFUpdate = false

	on error resume next

	xCtgryName = Split(Request("hidCtgryName"),",")
	xCtgryData = Split(Request("hidCtgryData"),",")
	xKataKubun = Split(Request("hidKataKubun"),",")
	
    xOldCode = Trim(xCtgryData(0))

	xSql = "SELECT SESSIONID FROM " & agstrWkTble
	xSql = xSql & " WHERE SESSIONID='" & Session.SessionID & "'"
	xSql = xSql & " AND 作成日時='" & agstrWkTime & "'"
	xSql = xSql & " AND 業者CD=" & agstrGyosyaCd
	xSql = xSql & " AND ITFコード='" & Trim(xCtgryData(0)) & "'"
	xSql = xSql & " AND メーカーコード='" & Trim(xCtgryData(2)) & "'"
	xSql = xSql & " AND メーカープライベートコード='" & Trim(xCtgryData(3)) & "'"
	xSql = xSql & " AND 共通商品コード='" & Trim(xCtgryData(4)) & "'"
	xResult = cfMkArraySearchData(xSql,xTemp,xData,false)
	select case xResult
	case SQL_NG		  '異常終了
		call csOutputLogTxt(err.number, "asITFUpdate(crwcommon.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf020")
		call asDisplayMsg(99)
		exit function	
	case SQL_DATA_NONE 'データ無し
		'Insert文作成
		xUpdFlg = 0
		If Request("OLDITFCD") <> "" Then
			xUpdFlg = 1
			xOldCode = Request("OLDITFCD")
		End If
		'ITFが未入力であればWMを作成しない
		If Request("OLDITFCD") = "" And xOldCode = "" Then
			asITFUpdate = true
			Exit Function
		End If		

	case SQL_SUCCESS  '成功
		'Update文作成
		xUpdFlg = 1
		If Request("OLDITFCD") <> Trim(xCtgryData(0)) Then
			xUpdFlg = 3
		End If
	end select

	objConn.BeginTrans
	call xDebugLog("crwcommon.asp","asITFUpdate",0,"","","","") '★★★デバッグログ
	
'2014/06/26 Add Start 食の安心二次対応 ITFデータ削除処理
    If Request("hidAddIUCode")="ITF_DEL" Then
    	If xUpdFlg = 1 Then
    		xSql = ""
	    	xSql = xSql & "DELETE FROM  " & agstrWkTble
	    	xSql = xSql & " WHERE SESSIONID = '" & Session.SessionID & "'"
		    xSql = xSql & "   AND 作成日時 = '" & agstrWkTime & "'"
    		xSql = xSql & "   AND 業者CD = " & agstrGyosyaCd
	    	xSql = xSql & "   AND ITFコード = '" & Trim(xCtgryData(0)) & "'"
		    xSql = xSql & "   AND メーカーコード = '" & Trim(xCtgryData(2)) & "'"
    		xSql = xSql & "   AND メーカープライベートコード = '" & Trim(xCtgryData(3)) & "'"
	    	xSql = xSql & "   AND 共通商品コード = '" & Trim(xCtgryData(4)) & "'"
			call xDebugLog("crwcommon.asp","asITFUpdate",3,Trim(xCtgryData(2)),Trim(xCtgryData(3)),Trim(xCtgryData(4)),xSql) '★★★デバッグログ
    	Else
'    		exit function
        End If
	ElseIf xUpdFlg = 3 Then
		agstrMessage = "&nbsp;&nbsp;&nbsp;入力されたITFコードは既に存在するため登録ができません。入力は取り消されました。"
		agITFDupFlg = 1
    Else
'2014/06/26 Add End
	
	If xUpdFlg = 0 Then
		'Insert文
		xSql = ""
		xSql = xSql & "INSERT INTO " & agstrWkTble
		xSql = xSql & "     ( SESSIONID"
		xSql = xSql & "     , 作成日時"
		xSql = xSql & "     , 業者CD"
		For xIdx = 0 To UBound(xCtgryName)
			xSql = xSql & " , [" & Trim(xCtgryName(xIdx)) & "]"
		Next		
		xSql = xSql & "     , [登録･更新･削除区分]"
		xSql = xSql & "     , ﾕｰｻﾞID"
		xSql = xSql & "     , 更新日付"
		xSql = xSql & ") VALUES("
		xSql = xSql & "       '" & Session.SessionID & "'"
		xSql = xSql & "     , '" & agstrWkTime & "'"
		xSql = xSql & "     ,  " & agstrGyosyaCd
		For xIdx = 0 To Ubound(xCtgryData)
			If Trim(xCtgryData(xIdx)) = "" And Trim(xKataKubun(xIdx)) = 0 Then
				xSql = xSql & " , NULL"
			Else
				xSql = xSql & " , '" & Trim(xCtgryData(xIdx)) & "'"
			End If
		Next
		xSql = xSql & "     , '1'"
		If agKanrenUserID<>"" Then
			xSql = xSql & " , '" & agKanrenUserID & "'"
		Else
			xSql = xSql & " , '" & Session("LogonID") & "'"
		End If
		xSql = xSql & "     , '" & agstrWkTime & "'"
		xSql = xSql & ")"
		
	Else
		'Update文
		xSql = ""
		xSql = xSql & "UPDATE " & agstrWkTble
		xSql = xSql & "   SET [登録･更新･削除区分] = '2'"
		xSql = xSql & "     , 更新日付 = '" & agstrWkTime & "'"
		For xIdx = 0 To UBound(xCtgryName)
			If Trim(xCtgryData(xIdx)) = "" And Trim(xKataKubun(xIdx)) = 0 Then
				xSql = xSql & ", [" & Trim(xCtgryName(xIdx)) & "] = NULL"
			Else
				xSql = xSql & ", [" & Trim(xCtgryName(xIdx)) & "] = '" & Trim(xCtgryData(xIdx)) & "'"
			End If
		Next
		xSql = xSql & " WHERE SESSIONID = '" & Session.SessionID & "'"
		xSql = xSql & "   AND 作成日時 = '" & agstrWkTime & "'"
		xSql = xSql & "   AND 業者CD = " & agstrGyosyaCd
'		xSql = xSql & "   AND ITFコード = '" & Trim(xCtgryData(0)) & "'"
		xSql = xSql & "   AND ITFコード = '" & Trim(xOldCode) & "'"
		xSql = xSql & "   AND メーカーコード = '" & Trim(xCtgryData(2)) & "'"
		xSql = xSql & "   AND メーカープライベートコード = '" & Trim(xCtgryData(3)) & "'"
		xSql = xSql & "   AND 共通商品コード = '" & Trim(xCtgryData(4)) & "'"
	End If
	call xDebugLog("crwcommon.asp","asITFUpdate",3,Trim(xCtgryData(2)),Trim(xCtgryData(3)),Trim(xCtgryData(4)),xSql) '★★★デバッグログ
'2014/06/26 Add Start 食の安心二次対応 ITFデータ削除処理
    End If
'2014/06/26 Add End
	
	objConn.execute xSql
	if err<>0 then
		objConn.RollbackTrans
		call csOutputLogTxt(err.number, "asITFUpdate(crwcommon.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf020")
		call asDisplayMsg(99)
		call xDebugLog("crwcommon.asp","asITFUpdate",2,Trim(xCtgryData(2)),Trim(xCtgryData(3)),Trim(xCtgryData(4)),xSql) '★★★デバッグログ
		exit function
	end if
	objConn.CommitTrans
	call xDebugLog("crwcommon.asp","asITFUpdate",1,"","","","") '★★★デバッグログ
	
	'ｼｽﾃﾑでの計算処理
	xSql = "SELECT * FROM WM_FDBITF情報 "
	xSql = xSql & " WHERE SESSIONID='" & Session.SessionID & "'"
	xSql = xSql & " AND 作成日時='" & agstrWkTime & "'"
	xSql = xSql & " AND 業者CD=" & agstrGyosyaCd
	xSql = xSql & " AND ITFコード='" & Trim(xCtgryData(0)) & "'"
	xSql = xSql & " AND メーカーコード='" & Trim(xCtgryData(2)) & "'"
	xSql = xSql & " AND メーカープライベートコード='" & Trim(xCtgryData(3)) & "'"
	xSql = xSql & " AND 共通商品コード='" & Trim(xCtgryData(4)) & "'"
	xResult = cfMkArraySearchData(xSql,xTemp,xData,false)
	select case xResult
	case SQL_SUCCESS
		Dim xKekka(3)
		xKekka(0)=0
		xKekka(1)=0
		xKekka(2)=0
		xKekka(3)=0
		'内装容積
		if xData(33,0)=0 then
			xKekka(0) = cint(xData(28,0))*cint(xData(29,0))*cint(xData(30,0))
			if len(xKekka(0))>=8 then
				xKekka(0)=0
			end if
		end if
		'ケース容積
		if xData(47,0)=0 then
			xKekka(1) = cint(xData(43,0))*cint(xData(44,0))*cint(xData(45,0))
			if len(xKekka(1))>=8 then
				xKekka(1)=0
			end if
		end if
		'容積
		if xData(61,0)=0 then
			xKekka(2) = cint(xData(57,0))*cint(xData(58,0))*cint(xData(59,0))
			if len(xKekka(2))>=8 then
				xKekka(2)=0
			end if
		end if
		'パレット容積
		if xData(76,0)=0 then
			xKekka(3) = cint(xData(72,0))*cint(xData(73,0))*cint(xData(74,0))
			if len(xKekka(3))>=8 then
				xKekka(3)=0
			end if
		end if

		objConn.BeginTrans
		call xDebugLog("crwcommon.asp","asITFUpdate",0,"","","","") '★★★デバッグログ
		
		xSql = "UPDATE WM_FDBITF情報 SET [パック（中装）容積]=" & xKekka(0)
		xSql = xSql & ",[ケース（外装）容積]=" & xKekka(1)			
		xSql = xSql & ",[梱（バンド掛・半裁品）容積]=" & xKekka(2)			
		xSql = xSql & ",パレット容積=" & xKekka(3)		
		if xUpdFlg = 0 then
			xSql = xSql & ",新規登録日付='" & format(Now(),"yyyy/mm/dd") & "'"
		end if
		xSql = xSql & ",最新変更日付='" & format(Now(),"yyyy/mm/dd") & "'"		
		xSql = xSql & " WHERE SESSIONID='" & Session.SessionID & "'"
		xSql = xSql & " AND 作成日時='" & agstrWkTime & "'"
		xSql = xSql & " AND 業者CD=" & agstrGyosyaCd
		xSql = xSql & " AND ITFコード='" & Trim(xCtgryData(0)) & "'"
		xSql = xSql & " AND メーカーコード='" & Trim(xCtgryData(2)) & "'"
		xSql = xSql & " AND メーカープライベートコード='" & Trim(xCtgryData(3)) & "'"
		xSql = xSql & " AND 共通商品コード='" & Trim(xCtgryData(4)) & "'"
		call xDebugLog("crwcommon.asp","asITFUpdate",3,Trim(xCtgryData(2)),Trim(xCtgryData(3)),Trim(xCtgryData(4)),xSql) '★★★デバッグログ
		objConn.execute xSql
		if err<>0 then
			objConn.RollbackTrans
			call csOutputLogTxt(err.number, "asITFUpdate(crwcommon.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf020")
			call asDisplayMsg(99)
			call xDebugLog("crwcommon.asp","asITFUpdate",2,Trim(xCtgryData(2)),Trim(xCtgryData(3)),Trim(xCtgryData(4)),xSql) '★★★デバッグログ
			exit function
		end if
		objConn.CommitTrans
		call xDebugLog("crwcommon.asp","asITFUpdate",1,"","","",xSql) '★★★デバッグログ
	
	end select
	
	'*ｲﾚｷﾞｭﾗｰ処理
	'ＩＴＦコード識別区分の自動更新 14桁⇒1,16桁⇒2
	xSql = "UPDATE WM_FDBITF情報 SET ＩＴＦコード識別区分="
	xSql = xSql & " CASE WHEN LEN(ITFコード) = 14 THEN 1 ELSE 2 END"
	xSql = xSql & " WHERE SESSIONID='" & Session.SessionID & "'"
	xSql = xSql & " AND 作成日時='" & agstrWkTime & "'"
	xSql = xSql & " AND 業者CD=" & agstrGyosyaCd
	xSql = xSql & " AND ITFコード='" & Trim(xCtgryData(0)) & "'"
	xSql = xSql & " AND メーカーコード='" & Trim(xCtgryData(2)) & "'"
	xSql = xSql & " AND メーカープライベートコード='" & Trim(xCtgryData(3)) & "'"
	xSql = xSql & " AND 共通商品コード='" & Trim(xCtgryData(4)) & "'"
	xSql = xSql & " AND LEN(ITFコード) IN (14,16)"
	call xDebugLog("crwcommon.asp","asITFUpdate",3,Trim(xCtgryData(2)),Trim(xCtgryData(3)),Trim(xCtgryData(4)),xSql) '★★★デバッグログ
	objConn.execute xSql
	if err<>0 then
		objConn.RollbackTrans
		call csOutputLogTxt(err.number, "asITFUpdate(crwcommon.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf020")
		call asDisplayMsg(99)
		call xDebugLog("crwcommon.asp","asITFUpdate",2,Trim(xCtgryData(2)),Trim(xCtgryData(3)),Trim(xCtgryData(4)),xSql) '★★★デバッグログ
		exit function
	end if

	asITFUpdate = true

End Function
%>

<%
Function asUtiwakeUpdate(ByVal apintCtgryCd)
'************************************************************************
'*  関数名　　: asUtiwakeUpdate() 
'*  版数　　　: 001
'*  機能概要　: 内訳情報をUpdate
'*  引数　　　: apintCtgryCd:ｶﾃｺﾞﾘｰCD
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2008/11/20 Rev 8.11.20 新規作成  by 土井
'*			  : 2014/06/26 Rev 14.6.19 食の安心２次対応  by 鶴田
'*			  : 2014/09/11 Rev 14.9.11 食の安心３次対応  by 西野
'************************************************************************
Dim xSql
Dim xTemp
Dim xResult
Dim xUpdFlg		'0:Insert 1:Update
Dim xCtgryName	'項目名
Dim xCtgryData	'入力ﾃﾞｰﾀ
Dim xKataKubun	'型区分(0：数値　1：文字)
Dim xIdx
Dim xData()
Dim xOldCode

	asUtiwakeUpdate = false

	on error resume next

	xCtgryName = Split(Request("hidCtgryName"),",")
	xCtgryData = Split(Request("hidCtgryData"),",")
	xKataKubun = Split(Request("hidKataKubun"),",")
	
    'xOldCode = xCtgryData(0)
    xOldCode =Trim(xCtgryData(4))

	xSql = "SELECT SESSIONID FROM " & agstrWkTble
	xSql = xSql & " WHERE SESSIONID='" & Session.SessionID & "'"
	xSql = xSql & " AND 作成日時='" & agstrWkTime & "'"
	xSql = xSql & " AND 業者CD=" & agstrGyosyaCd
	xSql = xSql & " AND メーカーコード='" & Trim(xCtgryData(1)) & "'"
	xSql = xSql & " AND メーカープライベートコード='" & Trim(xCtgryData(2)) & "'"
	xSql = xSql & " AND 共通商品コード='" & Trim(xCtgryData(3)) & "'"
	xSql = xSql & " AND 内訳商品のメーカープライベートコード='" & Trim(xCtgryData(4)) & "'"
	xResult = cfMkArraySearchData(xSql,xTemp,xData,false)
	select case xResult
	case SQL_NG		  '異常終了
		call csOutputLogTxt(err.number, "asUtiwakeUpdate(crwcommon.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf020")
		call asDisplayMsg(99)
		exit function	
	case SQL_DATA_NONE 'データ無し
		'Insert文作成
		xUpdFlg = 0
		If Request("OLDITFCD") <> "" Then
			xUpdFlg = 1
			xOldCode = Request("OLDITFCD")
		End If
		'内訳CDが未入力であればWMを作成しない
		If Request("OLDITFCD") = "" And xOldCode = "" Then
			asUtiwakeUpdate = true
			Exit Function
		End If	
	case SQL_SUCCESS  '成功
		'Update文作成
		xUpdFlg = 1
		If Request("OLDITFCD") <> Trim(xCtgryData(4)) Then
			xUpdFlg = 3
		End If
	end select

	objConn.BeginTrans
	call xDebugLog("crwcommon.asp","asUtiwakeUpdate",0,"","","","") '★★★デバッグログ
	
'2014/06/26 Add Start 食の安心二次対応 内訳データ削除処理
    If Request("hidAddIUCode") = "UTIWAKE_DEL" Then
    	If xUpdFlg = 1 Then
    		xSql = ""
	    	xSql = xSql & "DELETE FROM " & agstrWkTble
    		xSql = xSql & " WHERE SESSIONID = '" & Session.SessionID & "'"
		    xSql = xSql & "   AND 作成日時 = '" & agstrWkTime & "'"
	    	xSql = xSql & "   AND 業者CD = " & agstrGyosyaCd
    		xSql = xSql & "   AND メーカーコード = '" & Trim(xCtgryData(1)) & "'"
		    xSql = xSql & "   AND メーカープライベートコード = '" & Trim(xCtgryData(2)) & "'"
	    	xSql = xSql & "   AND 共通商品コード = '" & Trim(xCtgryData(3)) & "'"
    		xSql = xSql & "   AND 内訳商品のメーカープライベートコード = '" & Trim(xCtgryData(4)) & "'"
			call xDebugLog("crwcommon.asp","asUtiwakeUpdate",3,Trim(xCtgryData(2)),Trim(xCtgryData(3)),Trim(xCtgryData(4)),xSql) '★★★デバッグログ
    	Else
'    		exit function
        End If
	ElseIf xUpdFlg = 3 Then
		agstrMessage = "&nbsp;&nbsp;&nbsp;入力された内訳コードは既に存在するため登録ができません。入力は取り消されました。"
		agITFDupFlg = 2
    Else
'2014/06/26 Add End
	
	If xUpdFlg = 0 Then
		'Insert文
		xSql = ""
		xSql = xSql & "INSERT INTO " & agstrWkTble
		xSql = xSql & "     ( SESSIONID"
		xSql = xSql & "     , 作成日時"
		xSql = xSql & "     , 業者CD"
		For xIdx = 0 To UBound(xCtgryName)
			xSql = xSql & " , [" & Trim(xCtgryName(xIdx)) & "]"
		Next
		xSql = xSql & "     , [登録･更新･削除区分]"
		xSql = xSql & "     , ﾕｰｻﾞID"
		xSql = xSql & "     , 更新日付"
		xSql = xSql & ") VALUES ("
		xSql = xSql & "       '" & Session.SessionID & "'"
		xSql = xSql & "     , '" & agstrWkTime & "'"
		xSql = xSql & "     ,  " & agstrGyosyaCd
		For xIdx = 0 To UBound(xCtgryData)
			If Trim(xCtgryData(xIdx)) = "" And Trim(xKataKubun(xIdx)) = 0 Then
				xSql = xSql & " , NULL"		
			Else
				xSql = xSql & " , '" & Trim(xCtgryData(xIdx)) & "'"
			end if
		Next
		xSql = xSql & "     , '1'"
		If agKanrenUserID<>"" Then
			xSql = xSql & " , '" & agKanrenUserID & "'"
		Else
			xSql = xSql & " , '" & Session("LogonID") & "'"
		End If
		xSql = xSql & "     , '" & agstrWkTime & "'"
		xSql = xSql & ")"
	
	Else
		'Update文
		xSql = ""
		xSql = xSql & "UPDATE " & agstrWkTble
		xSql = xSql & "   SET [登録･更新･削除区分] = '2'"
		xSql = xSql & "   , 更新日付 = '" & agstrWkTime & "'"
		For xIdx = 0 To UBound(xCtgryName)
			If Trim(xCtgryData(xIdx)) = "" And Trim(xKataKubun(xIdx)) = 0 Then
				xSql = xSql & ", [" & Trim(xCtgryName(xIdx)) & "] = NULL"
			Else
				xSql = xSql & ", [" & Trim(xCtgryName(xIdx)) & "] = '" & Trim(xCtgryData(xIdx)) & "'"
			End If
		Next
		xSql = xSql & " WHERE SESSIONID = '" & Session.SessionID & "'"
		xSql = xSql & "   AND 作成日時 = '" & agstrWkTime & "'"
		xSql = xSql & "   AND 業者CD = " & agstrGyosyaCd
		xSql = xSql & "   AND メーカーコード = '" & Trim(xCtgryData(1)) & "'"
		xSql = xSql & "   AND メーカープライベートコード = '" & Trim(xCtgryData(2)) & "'"
		xSql = xSql & "   AND 共通商品コード = '" & Trim(xCtgryData(3)) & "'"
'		xSql = xSql & "   AND 内訳商品のメーカープライベートコード = '" & Trim(xCtgryData(4)) & "'"
		xSql = xSql & "   AND 内訳商品のメーカープライベートコード = '" & Trim(xOldCode) & "'"
	End If
	call xDebugLog("crwcommon.asp","asUtiwakeUpdate",3,Trim(xCtgryData(2)),Trim(xCtgryData(3)),Trim(xCtgryData(4)),xSql) '★★★デバッグログ
	
'2014/06/26 Add Start 食の安心二次対応 内訳データ削除処理
    End If
'2014/06/26 Add End
	
	
	objConn.execute xSql
	if err<>0 then
		objConn.RollbackTrans
		call csOutputLogTxt(err.number, "asUtiwakeUpdate(crwcommon.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf020")
		call asDisplayMsg(99)
		call xDebugLog("crwcommon.asp","asUtiwakeUpdate",2,Trim(xCtgryData(2)),Trim(xCtgryData(3)),Trim(xCtgryData(4)),xSql) '★★★デバッグログ
		exit function
	end if
	objConn.CommitTrans
	call xDebugLog("crwcommon.asp","asUtiwakeUpdate",1,"","","",xSql) '★★★デバッグログ
	
	asUtiwakeUpdate = true

End Function
%>

<%
Function asGazouUpdate(ByVal apintCtgryCd)
'************************************************************************
'*  関数名　　: asGazouUpdate() 
'*  版数　　　: 001
'*  機能概要　: 画像情報をUpdate
'*  引数　　　: apintCtgryCd:ｶﾃｺﾞﾘｰCD
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2008/11/20 Rev 8.11.20 新規作成  by 土井
'************************************************************************
Dim xSql
Dim xTemp
Dim xResult
Dim xUpdFlg		'0:Insert 1:Update
Dim xCtgryName	'項目名
Dim xCtgryData	'入力ﾃﾞｰﾀ
Dim xKataKubun	'型区分(0：数値　1：文字)
Dim xIdx
Dim xData()
Dim xComma

	asGazouUpdate = false

	on error resume next

	xCtgryName = Split(Request("hidCtgryName"),",")
	xCtgryData = Split(Request("hidCtgryData"),",")
	xKataKubun = Split(Request("hidKataKubun"),",")
	
	if Trim(xCtgryName(1))="" or isnull(Trim(xCtgryName(1))) then
		asGazouUpdate = true
		exit function
	end if
	
	xSql = "SELECT SESSIONID FROM " & agstrWkTble
	xSql = xSql & " WHERE SESSIONID='" & Session.SessionID & "'"
	xSql = xSql & " AND 作成日時='" & agstrWkTime & "'"
	xSql = xSql & " AND 業者CD=" & agstrGyosyaCd
	xSql = xSql & " AND 画像区分='" & Trim(xCtgryData(4)) & "'"
	xResult = cfMkArraySearchData(xSql,xTemp,xData,false)
	select case xResult
	case SQL_NG		  '異常終了
		call csOutputLogTxt(err.number, "asUtiwakeUpdate(crwcommon.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf020")
		call asDisplayMsg(99)
		exit function	
	case SQL_DATA_NONE 'データ無し
		'Insert文作成
		xUpdFlg = 0
	case SQL_SUCCESS  '成功
		'Update文作成
		xUpdFlg = 1
	end select

	objConn.BeginTrans
	call xDebugLog("crwcommon.asp","asGazouUpdate",0,"","","","") '★★★デバッグログ
	
	
	If xUpdFlg = 0 Then
		'Insert文
		xSql = ""
		xSql = xSql & "INSERT INTO " & agstrWkTble & ""
		xSql = xSql & "     ( SESSIONID"
		xSql = xSql & "     , 作成日時"
		xSql = xSql & "     , 業者CD"
		For xIdx = 0 To UBound(xCtgryName)
			xSql = xSql & " , [" & Trim(xCtgryName(xIdx)) & "]"
		Next
		xSql = xSql & "     , [登録･更新･削除区分]"
		xSql = xSql & "     , ﾕｰｻﾞID"
		xSql = xSql & "     , 更新日付"
		xSql = xSql & ") VALUES ("
		xSql = xSql & "       '" & Session.SessionID & "'"
		xSql = xSql & "     , '" & agstrWkTime & "'"
		xSql = xSql & "     , " & agstrGyosyaCd 'SESSION("wk_ComCD")
		For xIdx = 0 To UBound(xCtgryData)
			If Trim(xCtgryData(xIdx)) = "" And Trim(xKataKubun(xIdx)) = 0 Then
				If Trim(xCtgryName(xIdx)) = "画像登録更新日" then
					'画像登録更新日をUPDATE
					xSql = xSql & " , '" & Format(Now(),"yyyy/mm/dd") & "'"
				Else
					xSql = xSql & " , NULL"
				End If
			Else
				xSql = xSql & " , '" & Trim(xCtgryData(xIdx)) & "'"
			End If
		Next
		xSql = xSql & "     , '1'"
		If agKanrenUserID<>"" Then
			xSql = xSql & " , '" & agKanrenUserID & "'"
		Else
			xSql = xSql & " , '" & Session("LogonID") & "'"
		End If
		xSql = xSql & "     , '" & agstrWkTime & "'"
		xSql = xSql & ")"
		
	Else
		'Update文
		xSql = ""
		xSql = xSql & "UPDATE " & agstrWkTble
		xSql = xSql & "   SET [登録･更新･削除区分] = '2'"
		If agKanrenUserID<>"" then
			xSql = xSql & " , ﾕｰｻﾞID = '" & agKanrenUserID & "'"
		Else
			xSql = xSql & " , ﾕｰｻﾞID = '" & Session("LogonID") & "'"
		End If
		xSql = xSql & "     , 更新日付 = '" & agstrWkTime & "'"
		For xIdx = 0 To UBound(xCtgryName)
			If Trim(xCtgryData(xIdx)) = "" And Trim(xCtgryName(xIdx)) = "画像登録更新日" Then
				xSql = xSql & " , [" & Trim(xCtgryName(xIdx)) & "] = '" & format(Now(),"yyyy/mm/dd") & "'"
			ElseIf Trim(xCtgryData(xIdx)) = "" And Trim(xKataKubun(xIdx)) = 0 Then
				xSql = xSql & " , [" & Trim(xCtgryName(xIdx)) & "] = NULL"				
			Else
				xSql = xSql & " , [" & Trim(xCtgryName(xIdx)) & "] = '" & Trim(xCtgryData(xIdx)) & "'"
			End If
		Next
		xSql = xSql & " WHERE SESSIONID='" & Session.SessionID & "'"
		xSql = xSql & "   AND 作成日時='" & agstrWkTime & "'"
		xSql = xSql & "   AND 業者CD=" & agstrGyosyaCd
		xSql = xSql & "   AND 画像区分='" & Trim(xCtgryData(4)) & "'"
	End If
	
	
	call xDebugLog("crwcommon.asp","asGazouUpdate",3,"","","",xSql) '★★★デバッグログ
	
	objConn.execute xSql
	if err<>0 then
		objConn.RollbackTrans
		call csOutputLogTxt(err.number, "asGazouUpdate(crwcommon.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf020")
		call asDisplayMsg(99)
		call xDebugLog("crwcommon.asp","asGazouUpdate",2,"","","",xSql) '★★★デバッグログ
		exit function
	end if
	objConn.CommitTrans
	call xDebugLog("crwcommon.asp","asGazouUpdate",1,"","","","") '★★★デバッグログ
	
	asGazouUpdate = true

End Function
%>

<%
function asAspitSiyoKikanUpdate()
'************************************************************************
'*  関数名　　: asAspitSiyoKikanUpdate() 
'*  版数　　　: 001
'*  機能概要　: 添付ﾌｧｲﾙをUpdate(ASPIT使用期間)
'*  引数　　　: なし
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴  : 2009/11/04 新規作成  by 橋本
'************************************************************************
Dim xSql
Dim xTemp
Dim xResult
Dim xIdx
Dim xData()
Dim xWkMakerCd
Dim xWkMakerPrvCd
Dim xWkCmGoodsCd

	asAspitSiyoKikanUpdate = false

	on error resume next
	
	xWkMakerCd = Request("wkMakerCd")
	xWkMakerPrvCd = Request("wkMakerPrvCd")
	xWkCmGoodsCd = Request("wkCmGoodsCd")
	
	if xWkMakerCd="" or xWkMakerPrvCd="" or xWkCmGoodsCd="" then
		xSql = "SELECT メーカーコード,メーカープライベートコード,共通商品コード FROM WM_FDB商品情報_商品基本他"
		xSql = xSql & " WHERE SESSIONID='" & Session.SessionID & "'"
		xSql = xSql & " AND 作成日時='" & agstrWkTime & "'"
		xSql = xSql & " AND 業者CD=" & agstrGyosyaCd
		xResult = cfMkArraySearchData(xSql,xTemp,xData,false)
		select case xResult
		case SQL_NG		  '異常終了
			call csOutputLogTxt(err.number, "asAspitSiyoKikanUpdate(crwcommon.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf020")
			call asDisplayMsg(99)
			exit function	
		case SQL_DATA_NONE 'データ無し
			call asDisplayMsg(99)
			exit function
		case SQL_SUCCESS  '成功
			xWkMakerCd = xData(0,0)
			xWkMakerPrvCd = xData(1,0)
			xWkCmGoodsCd = xData(2,0)
		end select
	end if
	
		
	xSql = "SELECT SESSIONID FROM " & agstrWkTble
	xSql = xSql & " WHERE SESSIONID='" & Session.SessionID & "'"
	xSql = xSql & " AND 作成日時='" & agstrWkTime & "'"
	xSql = xSql & " AND 業者CD=" & agstrGyosyaCd
	xResult = cfMkArraySearchData(xSql,xTemp,xData,false)
	select case xResult
	case SQL_NG		  '異常終了
		call csOutputLogTxt(err.number, "asAspitSiyoKikanUpdate(crwcommon.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf020")
		call asDisplayMsg(99)
		exit function	
	case SQL_DATA_NONE 'データ無し
		call asDisplayMsg(99)
	case SQL_SUCCESS  '成功
		xSql = "UPDATE " & agstrWkTble
		xSql = xSql & " SET メーカーコード = '" & xWkMakerCd & "'"
		xSql = xSql & " ,メーカープライベートコード = '" & xWkMakerPrvCd & "'"
		xSql = xSql & " ,共通商品コード = '" & xWkCmGoodsCd & "'"
		if agKanrenUserID<>"" then
			xSql = xSql & " ,ﾕｰｻﾞID = '" & agKanrenUserID & "'"
		else
			xSql = xSql & " ,ﾕｰｻﾞID = '" & Session("LogonID") & "'"
		end if
		xSql = xSql & " ,更新日付 = '" & agstrWkTime & "'"
		xSql = xSql & " WHERE SESSIONID='" & Session.SessionID & "'"
		xSql = xSql & " AND 作成日時='" & agstrWkTime & "'"
	
		objConn.execute xSql
		if err<>0 then
			call csOutputLogTxt(err.number, "asGazouUpdate(crwcommon.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf020")
			call asDisplayMsg(99)
			exit function
		end if
	end select
	asAspitSiyoKikanUpdate = true

End Function
%>

<%
function asHinsituSyosaiUpdate()
'************************************************************************
'*  関数名　　: asHinsituSyosaiUpdate() 
'*  版数　　　: 001
'*  機能概要　: 添付ﾌｧｲﾙをUpdate(品質詳細)
'*  引数　　　: なし
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴  : 2009/11/04 新規作成  by 橋本
'************************************************************************
Dim xSql
Dim xTemp
Dim xResult
Dim xIdx
Dim xData()
Dim xWkMakerCd
Dim xWkMakerPrvCd
Dim xWkCmGoodsCd

	asHinsituSyosaiUpdate = false

	on error resume next
	
	if xWkMakerCd="" or xWkMakerPrvCd="" or xWkCmGoodsCd="" then
		xSql = "SELECT メーカーコード,メーカープライベートコード,共通商品コード FROM WM_FDB商品情報_商品基本他"
		xSql = xSql & " WHERE SESSIONID='" & Session.SessionID & "'"
		xSql = xSql & " AND 作成日時='" & agstrWkTime & "'"
		xSql = xSql & " AND 業者CD=" & agstrGyosyaCd
		xResult = cfMkArraySearchData(xSql,xTemp,xData,false)
		select case xResult
		case SQL_NG		  '異常終了
			call csOutputLogTxt(err.number, "asAspitSiyoKikanUpdate(crwcommon.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf020")
			call asDisplayMsg(99)
			exit function	
		case SQL_DATA_NONE 'データ無し
			call asDisplayMsg(99)
			exit function
		case SQL_SUCCESS  '成功
			xWkMakerCd = xData(0,0)
			xWkMakerPrvCd = xData(1,0)
			xWkCmGoodsCd = xData(2,0)
		end select
	end if
	
	xSql = "SELECT SESSIONID,メーカーコード FROM " & agstrWkTble
	xSql = xSql & " WHERE SESSIONID='" & Session.SessionID & "'"
	xSql = xSql & " AND 作成日時='" & agstrWkTime & "'"
	xSql = xSql & " AND 業者CD=" & agstrGyosyaCd
	xResult = cfMkArraySearchData(xSql,xTemp,xData,false)
	select case xResult
	case SQL_NG		  '異常終了
		call csOutputLogTxt(err.number, "asAspitSiyoKikanUpdate(crwcommon.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf020")
		call asDisplayMsg(99)
		exit function	
	case SQL_DATA_NONE 'データ無し
		call asDisplayMsg(99)
	case SQL_SUCCESS  '成功
		if xData(1,0) ="" then
			
			xSql = "UPDATE " & agstrWkTble
			xSql = xSql & " SET メーカーコード = '" & xWkMakerCd & "'"
			xSql = xSql & " ,メーカープライベートコード = '" & xWkMakerPrvCd & "'"
			xSql = xSql & " ,共通商品コード = '" & xWkCmGoodsCd & "'"
			if agKanrenUserID<>"" then
				xSql = xSql & " ,ﾕｰｻﾞID = '" & agKanrenUserID & "'"
			else
				xSql = xSql & " ,ﾕｰｻﾞID = '" & Session("LogonID") & "'"
			end if
			xSql = xSql & " ,更新日付 = '" & agstrWkTime & "'"
			xSql = xSql & " WHERE SESSIONID='" & Session.SessionID & "'"
			xSql = xSql & " AND 作成日時='" & agstrWkTime & "'"
			
			call xDebugLog("crwcommon.asp","asHinsituSyosaiUpdate",3,Trim(xWkMakerCd),Trim(xWkMakerPrvCd),Trim(xWkCmGoodsCd),xSql) '★★★デバッグログ
			objConn.execute xSql
			if err<>0 then
				call csOutputLogTxt(err.number, "asHinsituSyosaiUpdate(crwcommon.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf020")
				call asDisplayMsg(99)
				call xDebugLog("crwcommon.asp","asHinsituSyosaiUpdate",2,Trim(xWkMakerCd),Trim(xWkMakerPrvCd),Trim(xWkCmGoodsCd),xSql) '★★★デバッグログ
				exit function
			end if
		end if
	end select
	asHinsituSyosaiUpdate = true

End Function
%>

<%
Function afInsUpdWorkTtoMasterT()
'************************************************************************
'*  関数名　　: afInsUpdWorkTtoMasterT() 
'*  版数　　　: 001
'*  機能概要　: 更新対象のﾃﾞｰﾀをﾏｽﾀﾃｰﾌﾞﾙにInsert
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2008/11/20 Rev 8.11.20 新規作成  by 土井
'*			  : 2010/06/29 Rev 10.6.29 食の安心改善対応（一時保存、複写機能他） by M.Iiduka
'*			  : 2014/05/08 Rev 14.4.24 食の安心１次対応 (DB項目追加他) by 鶴田
'*			  : Rev 16.12.14 マスタ登録処理後における一時保存(TMP)データ残骸削除処理の条件句にTMP作成日時を追加 by 藤本
'************************************************************************
Dim xSql
Dim xTemp
Dim xResult
Dim xData()
Dim xIdx
Dim xIdx2
Dim xIdx3
Dim cntest
Dim xCnt
Dim xWKData()
Dim xMastData()
Dim xTempData
Dim xInsertFlg
Dim xTmpDelete()
Dim xTmpDeleteCount
Dim xSousaDate

	afInsUpdWorkTtoMasterT = false

	'on error resume next

	'重複ｷｰﾁｪｯｸ
	if afRepeatChk()<>0 then
		exit function
	end if
	
	'操作監視履歴(登録開始)
	xSousaDate = cfSetDatetime
	If PG_KANSHI="ON" Then
		Call cfSrchWriteLog(False, xSousaDate)
	End If
	
	'**ｲﾚｷﾞｭﾗｰﾃﾞｰﾀｾｯﾄ
	'*同一JAN存在数Update
	xSql = "UPDATE WM_FDB商品情報_商品基本他 SET 同一JAN存在数 = 1 "
	xSql = xSql & "WHERE SESSIONID='" & Session.SessionID & "' AND 作成日時='" & agstrWkTime & "'"
	xSql = xSql & " AND メーカーコード='" & Request("wkMakerCd") & "'"
	xSql = xSql & " AND メーカープライベートコード='" & Request("wkMakerPrvCd") & "'"
	xSql = xSql & " AND 共通商品コード='" & Request("wkCmGoodsCd") & "'"
	call xDebugLog("crwcommon.asp","afInsUpdWorkTtoMasterT",3,Trim(Request("wkMakerCd")),Trim(Request("wkMakerPrvCd")),Trim(Request("wkCmGoodsCd")),xSql) '★★★デバッグログ
	objConn.execute xSql
	if err<>0 then
		call csOutputLogTxt(err.number, "afInsUpdWorkTtoMasterT(crwcommon.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf020")
		call xDebugLog("crwcommon.asp","afInsUpdWorkTtoMasterT",2,Trim(Request("wkMakerCd")),Trim(Request("wkMakerPrvCd")),Trim(Request("wkCmGoodsCd")),xSql) '★★★デバッグログ
		exit function
	end if
	
	'*内訳商品数Update
	xSql = "SELECT COUNT(メーカーコード) FROM WM_FDB内訳情報 "
	xSql = xSql & "WHERE SESSIONID='" & Session.SessionID & "' AND 作成日時='" & agstrWkTime & "'"
	xSql = xSql & " AND メーカーコード='" & Request("wkMakerCd") & "'"
	xSql = xSql & " AND メーカープライベートコード='" & Request("wkMakerPrvCd") & "'"
	xSql = xSql & " AND 共通商品コード='" & Request("wkCmGoodsCd") & "'"
	call cfMkArraySearchData(xSql,xTemp,xData,false)
	
	xSql = ""
	xSql = "UPDATE WM_FDB商品情報_商品基本他 SET 内訳商品数 = " & cint(xData(0,0))
	xSql = xSql & " WHERE SESSIONID='" & Session.SessionID & "' AND 作成日時='" & agstrWkTime & "'"
	xSql = xSql & " AND メーカーコード='" & Request("wkMakerCd") & "'"
	xSql = xSql & " AND メーカープライベートコード='" & Request("wkMakerPrvCd") & "'"
	xSql = xSql & " AND 共通商品コード='" & Request("wkCmGoodsCd") & "'"
	call xDebugLog("crwcommon.asp","afInsUpdWorkTtoMasterT",3,Trim(Request("wkMakerCd")),Trim(Request("wkMakerPrvCd")),Trim(Request("wkCmGoodsCd")),xSql) '★★★デバッグログ
	objConn.execute xSql
	if err<>0 then
		call csOutputLogTxt(err.number, "afInsUpdWorkTtoMasterT(crwcommon.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf020")
		call xDebugLog("crwcommon.asp","afInsUpdWorkTtoMasterT",2,Trim(Request("wkMakerCd")),Trim(Request("wkMakerPrvCd")),Trim(Request("wkCmGoodsCd")),xSql) '★★★デバッグログ
		exit function
	end if
	
	'*基本情報の更新日/納価･条件情報の更新日/品質系情報･栄養情報の更新日をUpdate
	if afUpdKosinbi()=false then
		exit function
	end if

	objConn.BeginTrans
	
	xInsertFlg=false

	'①商品基本
	xSql = "SELECT * FROM WM_FDB商品情報_商品基本他 "
	xSql = xSql & "WHERE SESSIONID = '" & Session.SessionID & "' "
	xSql = xSql & "AND 作成日時 = '" & agstrWkTime & "'"
	xResult = cfMkArraySearchData(xSql,xTemp,xData,false)
	select case xResult
	case SQL_NG			'異常終了
		objConn.RollbackTrans
		call csOutputLogTxt(err.number, "afInsUpdWorkTtoMasterT(crwcommon.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf020")
		exit function	
	case SQL_DATA_NONE	'データ無し
	case SQL_SUCCESS	'データ有り
		agstrTransferMakerName = xData(76,0)
		agstrTransferItemName = xData(83,0)
		agstrTransferMakerItemKana = xData(81,0)
		ReDim xTempData(ubound(xData,1)-3) '取得WKの後3項目は不要
		for xIdx=0 to ubound(xData,1)-3
			xTempData(xIdx)=xData(xIdx,0)
		next
		ReDim xWKData(ubound(xTempData)-3) '取得WKの頭3項目は不要
		for xIdx=0 to ubound(xWKData)
			xWKData(xIdx)=xTempData(xIdx+3)
		next
		xSql = ""
		if agblTblFlg=1 then
			xSql = "SELECT * FROM M_FDB商品情報_商品基本他_企業 "
			xSql = xSql & "WHERE 企業CD=" & agstrGyosyaCd
		else
			xSql = "SELECT * FROM M_FDB商品情報_商品基本他 "
			xSql = xSql & "WHERE 業者CD=" & agstrGyosyaCd
		end if
		xSql = xSql & " AND メーカーコード='" & Request("wkMakerCd") & "'"
		xSql = xSql & " AND メーカープライベートコード='" & Request("wkMakerPrvCd") & "'"
		xSql = xSql & " AND 共通商品コード='" & Request("wkCmGoodsCd") & "'"	
		xResult = cfMkArraySearchData(xSql,xTemp,xData,false)
		select case xResult
		case SQL_NG			'異常終了
			objConn.RollbackTrans
			call csOutputLogTxt(err.number, "afInsUpdWorkTtoMasterT(crwcommon.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf020")
			exit function	
		case SQL_DATA_NONE	'データ無し
		case SQL_SUCCESS	'データ有り
			ReDim xMastData(ubound(xData,1)-3) '取得Mの後3項目は不要
			for xIdx=0 to ubound(xData,1)-3
				xMastData(xIdx)=xData(xIdx,0)
			next
			'一応チェックのため
			if ubound(xMastData) = ubound(xWKData) then
				for xIdx=0 to ubound(xMastData)
					if not isNull(xMastData(xIdx)) and not isNull(xWKData(xIdx)) then
						if cstr(xMastData(xIdx))<>cstr(xWKData(xIdx)) then
							xInsertFlg = true
							exit for
						end if
					end if
				next
			else
				asDisplayMsg(11)
				exit Function
			end if
		end select
	end select

	'②ITF情報
    '16_019にてITF、内訳、画像は事前チェックを行わず直接INSERTを行う形に変更
	
	if xInsertFlg = false then
		'③ｱﾚﾙｹﾞﾝ他
		Dim xTempAllergen
		xTempAllergen = "[アレルギー物質：小麦],[アレルギー物質：そば],[アレルギー物質：卵],[アレルギー物質：乳],[アレルギー物質：落花生],[推奨以下のアレルギー物質確認実施],[アレルギー物質：あわび]"
		xTempAllergen = xTempAllergen & ",[アレルギー物質：いか],[アレルギー物質：いくら],[アレルギー物質：えび],[アレルギー物質：オレンジ],[アレルギー物質：かに],[アレルギー物質：キウイフルーツ],[アレルギー物質：牛肉]"
		xTempAllergen = xTempAllergen & ",[アレルギー物質：くるみ],[アレルギー物質：さけ],[アレルギー物質：さば],[アレルギー物質：大豆],[アレルギー物質：鶏肉],[アレルギー物質：豚肉],[アレルギー物質：まつたけ],[アレルギー物質：もも]"
		xTempAllergen = xTempAllergen & ",[アレルギー物質：やまいも],[アレルギー物質：りんご],[アレルギー物質：ゼラチン],[アレルギー物質：バナナ],[アレルギー物質：魚介類],[主原料の遺伝子組み換え区分],[主原料の遺伝子組み換え表示の有無]"
		xTempAllergen = xTempAllergen & ",[主原料の遺伝子組み換え義務表示],[アレルギー物質：カシューナッツ],[アレルギー物質：ごま],[アレルギー物質：アーモンド]"
		
		xSql = "SELECT " & xTempAllergen & " FROM WM_FDB商品情報_ｱﾚﾙｹﾞﾝ他 "
		xSql = xSql & "WHERE SESSIONID = '" & Session.SessionID & "' "
		xSql = xSql & "AND 作成日時 = '" & agstrWkTime & "'"
		xResult = cfMkArraySearchData(xSql,xTemp,xWKData,false)
		select case xResult
		case SQL_NG			'異常終了
			objConn.RollbackTrans
			call csOutputLogTxt(err.number, "afInsUpdWorkTtoMasterT(crwcommon.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf020")
			exit function	
		case SQL_DATA_NONE	'データ無し
		case SQL_SUCCESS	'データ有り
			xSql = ""
			xSql = xSql & "SELECT " & xTempAllergen
			if agblTblFlg=1 then
				xSql = xSql & "  FROM M_FDB商品情報_ｱﾚﾙｹﾞﾝ他_企業 M_FDB商品情報_ｱﾚﾙｹﾞﾝ他"
				xSql = xSql & "  LEFT JOIN M_FDB商品情報_ｱﾚﾙｹﾞﾝ他_特定ﾕｰｻﾞ専用_企業"
				xSql = xSql & "    ON M_FDB商品情報_ｱﾚﾙｹﾞﾝ他_特定ﾕｰｻﾞ専用_企業.企業CD = M_FDB商品情報_ｱﾚﾙｹﾞﾝ他.企業CD"
				xSql = xSql & "   AND M_FDB商品情報_ｱﾚﾙｹﾞﾝ他_特定ﾕｰｻﾞ専用_企業.メーカーコード = M_FDB商品情報_ｱﾚﾙｹﾞﾝ他.メーカーコード"
				xSql = xSql & "   AND M_FDB商品情報_ｱﾚﾙｹﾞﾝ他_特定ﾕｰｻﾞ専用_企業.メーカープライベートコード = M_FDB商品情報_ｱﾚﾙｹﾞﾝ他.メーカープライベートコード"
				xSql = xSql & "   AND M_FDB商品情報_ｱﾚﾙｹﾞﾝ他_特定ﾕｰｻﾞ専用_企業.共通商品コード = M_FDB商品情報_ｱﾚﾙｹﾞﾝ他.共通商品コード"
				xSql = xSql & " WHERE M_FDB商品情報_ｱﾚﾙｹﾞﾝ他.企業CD=" & agstrGyosyaCd
			else
				xSql = xSql & "  FROM M_FDB商品情報_ｱﾚﾙｹﾞﾝ他 "
				xSql = xSql & "  LEFT JOIN M_FDB商品情報_ｱﾚﾙｹﾞﾝ他_特定ﾕｰｻﾞ専用"
				xSql = xSql & "    ON M_FDB商品情報_ｱﾚﾙｹﾞﾝ他_特定ﾕｰｻﾞ専用.業者CD = M_FDB商品情報_ｱﾚﾙｹﾞﾝ他.業者CD"
				xSql = xSql & "   AND M_FDB商品情報_ｱﾚﾙｹﾞﾝ他_特定ﾕｰｻﾞ専用.メーカーコード = M_FDB商品情報_ｱﾚﾙｹﾞﾝ他.メーカーコード"
				xSql = xSql & "   AND M_FDB商品情報_ｱﾚﾙｹﾞﾝ他_特定ﾕｰｻﾞ専用.メーカープライベートコード = M_FDB商品情報_ｱﾚﾙｹﾞﾝ他.メーカープライベートコード"
				xSql = xSql & "   AND M_FDB商品情報_ｱﾚﾙｹﾞﾝ他_特定ﾕｰｻﾞ専用.共通商品コード = M_FDB商品情報_ｱﾚﾙｹﾞﾝ他.共通商品コード"
				xSql = xSql & " WHERE M_FDB商品情報_ｱﾚﾙｹﾞﾝ他.業者CD=" & agstrGyosyaCd
			end if
			xSql = xSql & " AND M_FDB商品情報_ｱﾚﾙｹﾞﾝ他.メーカーコード='" & Request("wkMakerCd") & "'"
			xSql = xSql & " AND M_FDB商品情報_ｱﾚﾙｹﾞﾝ他.メーカープライベートコード='" & Request("wkMakerPrvCd") & "'"
			xSql = xSql & " AND M_FDB商品情報_ｱﾚﾙｹﾞﾝ他.共通商品コード='" & Request("wkCmGoodsCd") & "'"	
			xResult = cfMkArraySearchData(xSql,xTemp,xMastData,false)
			select case xResult
			case SQL_NG			'異常終了
				call csOutputLogTxt(err.number, "afInsUpdWorkTtoMasterT(crwcommon.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf020")
				exit function	
			case SQL_DATA_NONE	'データ無し
			case SQL_SUCCESS	'データ有り
				'一応チェックのため
				if ubound(xMastData) = ubound(xWKData) then
					for xIdx=0 to ubound(xMastData)
						if not isNull(xMastData(xIdx, 0)) and not isNull(xWKData(xIdx, 0)) then
							if cstr(xMastData(xIdx, 0))<>cstr(xWKData(xIdx, 0)) then
								xInsertFlg = true
								exit for
							end if
						end if
					next
				else
					asDisplayMsg(11)
					exit Function
				end if
			end select

		end select
	end if 

	if xInsertFlg = false then
		'④価格他
		xSql = "SELECT * FROM WM_FDB商品情報_価格他 "
		xSql = xSql & "WHERE SESSIONID = '" & Session.SessionID & "' "
		xSql = xSql & "AND 作成日時 = '" & agstrWkTime & "'"
		xResult = cfMkArraySearchData(xSql,xTemp,xData,false)
		select case xResult
		case SQL_NG			'異常終了
			objConn.RollbackTrans
			call csOutputLogTxt(err.number, "afInsUpdWorkTtoMasterT(crwcommon.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf020")
			exit function	
		case SQL_DATA_NONE	'データ無し
		case SQL_SUCCESS	'データ有り
			ReDim xTempData(ubound(xData,1)-3) '取得WKの後3項目は不要
			for xIdx=0 to ubound(xData,1)-3
				xTempData(xIdx)=xData(xIdx,0)
			next
			ReDim xWKData(ubound(xTempData)-2) '取得WKの頭2項目は不要
			for xIdx=0 to ubound(xWKData)
				xWKData(xIdx)=xTempData(xIdx+2)
			next
			xSql = ""
			if agblTblFlg=1 then
				xSql = "SELECT * FROM M_FDB商品情報_価格他_企業 "
				xSql = xSql & "WHERE 企業CD=" & agstrGyosyaCd
			else
				xSql = "SELECT * FROM M_FDB商品情報_価格他 "
				xSql = xSql & "WHERE 業者CD=" & agstrGyosyaCd
			end if
			xSql = xSql & " AND メーカーコード='" & Request("wkMakerCd") & "'"
			xSql = xSql & " AND メーカープライベートコード='" & Request("wkMakerPrvCd") & "'"
			xSql = xSql & " AND 共通商品コード='" & Request("wkCmGoodsCd") & "'"
			xResult = cfMkArraySearchData(xSql,xTemp,xData,false)
			select case xResult
			case SQL_NG			'異常終了
				call csOutputLogTxt(err.number, "afInsUpdWorkTtoMasterT(crwcommon.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf020")
				exit function	
			case SQL_DATA_NONE	'データ無し
			case SQL_SUCCESS	'データ有り
				ReDim xMastData(ubound(xData,1)-3) '取得Mの後3項目は不要
				for xIdx=0 to ubound(xData,1)-3
					xMastData(xIdx)=xData(xIdx,0)
				next
				'一応チェックのため
				if ubound(xMastData) = ubound(xWKData) then
					for xIdx=0 to ubound(xMastData)
						if not isNull(xMastData(xIdx)) and not isNull(xWKData(xIdx)) then
							if cstr(xMastData(xIdx))<>cstr(xWKData(xIdx)) then
								xInsertFlg = true
								exit for
							end if
						end if
					next
				else
					asDisplayMsg(11)
					exit Function
				end if
			end select
		end select
	end if
	
	if xInsertFlg = false then
		'⑤計算用栄養成分
		xSql = "SELECT * FROM WM_FDB商品情報_計算用栄養成分 "
		xSql = xSql & "WHERE SESSIONID = '" & Session.SessionID & "' "
		xSql = xSql & "AND 作成日時 = '" & agstrWkTime & "'"
		xResult = cfMkArraySearchData(xSql,xTemp,xData,false)
		select case xResult
		case SQL_NG			'異常終了
			objConn.RollbackTrans
			call csOutputLogTxt(err.number, "afInsUpdWorkTtoMasterT(crwcommon.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf020")
			exit function	
		case SQL_DATA_NONE	'データ無し
		case SQL_SUCCESS	'データ有り
			ReDim xTempData(ubound(xData,1)-3) '取得WKの後3項目は不要
			for xIdx=0 to ubound(xData,1)-3
				xTempData(xIdx)=xData(xIdx,0)
			next
			ReDim xWKData(ubound(xTempData)-2) '取得WKの頭2項目は不要
			for xIdx=0 to ubound(xWKData)
				xWKData(xIdx)=xTempData(xIdx+2)
			next
			xSql = ""
			if agblTblFlg=1 then
				xSql = "SELECT * FROM M_FDB商品情報_計算用栄養成分_企業 "
				xSql = xSql & "WHERE 企業CD=" & agstrGyosyaCd
			else
				xSql = "SELECT * FROM M_FDB商品情報_計算用栄養成分 "
				xSql = xSql & "WHERE 業者CD=" & agstrGyosyaCd
			end if
			xSql = xSql & " AND メーカーコード='" & Request("wkMakerCd") & "'"
			xSql = xSql & " AND メーカープライベートコード='" & Request("wkMakerPrvCd") & "'"
			xSql = xSql & " AND 共通商品コード='" & Request("wkCmGoodsCd") & "'"	
			xResult = cfMkArraySearchData(xSql,xTemp,xData,false)
			select case xResult
			case SQL_NG			'異常終了
				objConn.RollbackTrans
				call csOutputLogTxt(err.number, "afInsUpdWorkTtoMasterT(crwcommon.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf020")
				exit function	
			case SQL_DATA_NONE	'データ無し
			case SQL_SUCCESS	'データ有り
				ReDim xMastData(ubound(xData,1)-3) '取得Mの後3項目は不要
				for xIdx=0 to ubound(xData,1)-3
					xMastData(xIdx)=xData(xIdx,0)
				next
				'一応チェックのため
				if ubound(xMastData) = ubound(xWKData) then
					for xIdx=0 to ubound(xMastData)
						if not isNull(xMastData(xIdx)) and not isNull(xWKData(xIdx)) then
							if cstr(xMastData(xIdx))<>cstr(xWKData(xIdx)) then
								xInsertFlg = true
								exit for
							end if
						end if
					next
				else
					asDisplayMsg(11)
					exit Function
				end if
			end select
		end select
	end if
	
	if xInsertFlg = false then
		'⑥表示1
		xSql = "SELECT * FROM WM_FDB商品情報_表示1 "
		xSql = xSql & "WHERE SESSIONID = '" & Session.SessionID & "' "
		xSql = xSql & "AND 作成日時 = '" & agstrWkTime & "'"
		xResult = cfMkArraySearchData(xSql,xTemp,xData,false)
		select case xResult
		case SQL_NG			'異常終了
			objConn.RollbackTrans
			call csOutputLogTxt(err.number, "afInsUpdWorkTtoMasterT(crwcommon.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf020")
			exit function	
		case SQL_DATA_NONE	'データ無し
		case SQL_SUCCESS	'データ有り
			ReDim xTempData(ubound(xData,1)-3) '取得WKの後3項目は不要
			for xIdx=0 to ubound(xData,1)-3
				xTempData(xIdx)=xData(xIdx,0)
			next
			ReDim xWKData(ubound(xTempData)-2) '取得WKの頭2項目は不要
			for xIdx=0 to ubound(xWKData)
				xWKData(xIdx)=xTempData(xIdx+2)
			next
			xSql = ""
			if agblTblFlg=1 then
				xSql = "SELECT * FROM M_FDB商品情報_表示1_企業 "
				xSql = xSql & "WHERE 企業CD=" & agstrGyosyaCd
			else
				xSql = "SELECT * FROM M_FDB商品情報_表示1 "
				xSql = xSql & "WHERE 業者CD=" & agstrGyosyaCd
			end if
			xSql = xSql & " AND メーカーコード='" & Request("wkMakerCd") & "'"
			xSql = xSql & " AND メーカープライベートコード='" & Request("wkMakerPrvCd") & "'"
			xSql = xSql & " AND 共通商品コード='" & Request("wkCmGoodsCd") & "'"	
			xResult = cfMkArraySearchData(xSql,xTemp,xData,false)
			select case xResult
			case SQL_NG			'異常終了
				call csOutputLogTxt(err.number, "afInsUpdWorkTtoMasterT(crwcommon.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf020")
				exit function	
			case SQL_DATA_NONE	'データ無し
			case SQL_SUCCESS	'データ有り
				ReDim xMastData(ubound(xData,1)-3) '取得Mの後3項目は不要
				for xIdx=0 to ubound(xData,1)-3
					xMastData(xIdx)=xData(xIdx,0)
				next
				'一応チェックのため
				if ubound(xMastData) = ubound(xWKData) then
					for xIdx=0 to ubound(xMastData)
						if not isNull(xMastData(xIdx)) and not isNull(xWKData(xIdx)) then
							if cstr(xMastData(xIdx))<>cstr(xWKData(xIdx)) then
								xInsertFlg = true
								exit for
							end if
						end if
					next
				else
					asDisplayMsg(11)
					exit Function
				end if
			end select
		end select
	
	end if
	
	if xInsertFlg = false then
		'⑦表示2
		xSql = "SELECT * FROM WM_FDB商品情報_表示2 "
		xSql = xSql & "WHERE SESSIONID = '" & Session.SessionID & "' "
		xSql = xSql & "AND 作成日時 = '" & agstrWkTime & "'"
		xResult = cfMkArraySearchData(xSql,xTemp,xData,false)
		select case xResult
		case SQL_NG			'異常終了
			objConn.RollbackTrans
			call csOutputLogTxt(err.number, "afInsUpdWorkTtoMasterT(crwcommon.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf020")
			exit function	
		case SQL_DATA_NONE	'データ無し
		case SQL_SUCCESS	'データ有り
			ReDim xTempData(ubound(xData,1)-3) '取得WKの後3項目は不要
			for xIdx=0 to ubound(xData,1)-3
				xTempData(xIdx)=xData(xIdx,0)
			next
			ReDim xWKData(ubound(xTempData)-2) '取得WKの頭2項目は不要
			for xIdx=0 to ubound(xWKData)
				xWKData(xIdx)=xTempData(xIdx+2)
			next
			xSql = ""
			if agblTblFlg=1 then
				xSql = "SELECT * FROM M_FDB商品情報_表示2_企業 "
				xSql = xSql & "WHERE 企業CD=" & agstrGyosyaCd
			else
				xSql = "SELECT * FROM M_FDB商品情報_表示2 "
				xSql = xSql & "WHERE 業者CD=" & agstrGyosyaCd
			end if
			xSql = xSql & " AND メーカーコード='" & Request("wkMakerCd") & "'"
			xSql = xSql & " AND メーカープライベートコード='" & Request("wkMakerPrvCd") & "'"
			xSql = xSql & " AND 共通商品コード='" & Request("wkCmGoodsCd") & "'"	
			xResult = cfMkArraySearchData(xSql,xTemp,xData,false)
			select case xResult
			case SQL_NG			'異常終了
				objConn.RollbackTrans
				call csOutputLogTxt(err.number, "afInsUpdWorkTtoMasterT(crwcommon.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf020")
				exit function	
			case SQL_DATA_NONE	'データ無し
			case SQL_SUCCESS	'データ有り
				ReDim xMastData(ubound(xData,1)-3) '取得Mの後3項目は不要
				for xIdx=0 to ubound(xData,1)-3
					xMastData(xIdx)=xData(xIdx,0)
				next
				'一応チェックのため
				if ubound(xMastData) = ubound(xWKData) then
					for xIdx=0 to ubound(xMastData)
						if not isNull(xMastData(xIdx)) and not isNull(xWKData(xIdx)) then
						if cstr(xMastData(xIdx))<>cstr(xWKData(xIdx)) then
								xInsertFlg = true
								exit for
							end if
						end if
					next
				else
					asDisplayMsg(11)
					exit Function
				end if
			end select
		end select

	end if
	
	if xInsertFlg = false then
		'⑧表示用栄養成分
		xSql = "SELECT * FROM WM_FDB商品情報_表示用栄養成分 "
		xSql = xSql & "WHERE SESSIONID = '" & Session.SessionID & "' "
		xSql = xSql & "AND 作成日時 = '" & agstrWkTime & "'"
		xResult = cfMkArraySearchData(xSql,xTemp,xData,false)
		select case xResult
		case SQL_NG			'異常終了
			objConn.RollbackTrans
			call csOutputLogTxt(err.number, "afInsUpdWorkTtoMasterT(crwcommon.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf020")
			exit function	
		case SQL_DATA_NONE	'データ無し
		case SQL_SUCCESS	'データ有り
			ReDim xTempData(ubound(xData,1)-3) '取得WKの後3項目は不要
			for xIdx=0 to ubound(xData,1)-3
				xTempData(xIdx)=xData(xIdx,0)
			next
			ReDim xWKData(ubound(xTempData)-2) '取得WKの頭2項目は不要
			for xIdx=0 to ubound(xWKData)
				xWKData(xIdx)=xTempData(xIdx+2)
			next
			xSql = ""
			if agblTblFlg=1 then
				xSql = "SELECT * FROM M_FDB商品情報_表示用栄養成分_企業 "
				xSql = xSql & "WHERE 企業CD=" & agstrGyosyaCd
			else
				xSql = "SELECT * FROM M_FDB商品情報_表示用栄養成分 "
				xSql = xSql & "WHERE 業者CD=" & agstrGyosyaCd
			end if
			xSql = xSql & " AND メーカーコード='" & Request("wkMakerCd") & "'"
			xSql = xSql & " AND メーカープライベートコード='" & Request("wkMakerPrvCd") & "'"
			xSql = xSql & " AND 共通商品コード='" & Request("wkCmGoodsCd") & "'"	
			xResult = cfMkArraySearchData(xSql,xTemp,xData,false)
			select case xResult
			case SQL_NG			'異常終了
				objConn.RollbackTrans
				call csOutputLogTxt(err.number, "afInsUpdWorkTtoMasterT(crwcommon.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf020")
				exit function	
			case SQL_DATA_NONE	'データ無し
			case SQL_SUCCESS	'データ有り
				ReDim xMastData(ubound(xData,1)-3) '取得Mの後3項目は不要
				for xIdx=0 to ubound(xData,1)-3
					xMastData(xIdx)=xData(xIdx,0)
				next
				'一応チェックのため
				if ubound(xMastData) = ubound(xWKData) then
					for xIdx=0 to ubound(xMastData)
						if not isNull(xMastData(xIdx)) and not isNull(xWKData(xIdx)) then
							if cstr(xMastData(xIdx))<>cstr(xWKData(xIdx)) then
								xInsertFlg = true
								exit for
							end if
						end if
					next
				else
					asDisplayMsg(11)
					exit Function
				end if
			end select
		end select
	
	end if

	if xInsertFlg = false then
		'⑨品質一般
		xSql = "SELECT * FROM WM_FDB商品情報_品質一般 "
		xSql = xSql & "WHERE SESSIONID = '" & Session.SessionID & "' "
		xSql = xSql & "AND 作成日時 = '" & agstrWkTime & "'"
		xResult = cfMkArraySearchData(xSql,xTemp,xData,false)
		select case xResult
		case SQL_NG			'異常終了
			objConn.RollbackTrans
			call csOutputLogTxt(err.number, "afInsUpdWorkTtoMasterT(crwcommon.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf020")
			exit function	
		case SQL_DATA_NONE	'データ無し
		case SQL_SUCCESS	'データ有り
			ReDim xTempData(ubound(xData,1)-3) '取得WKの後3項目は不要
			for xIdx=0 to ubound(xData,1)-3
				xTempData(xIdx)=xData(xIdx,0)
			next
			ReDim xWKData(ubound(xTempData)-2) '取得WKの頭2項目は不要
			for xIdx=0 to ubound(xWKData)
				xWKData(xIdx)=xTempData(xIdx+2)
			next
			xSql = ""
			if agblTblFlg=1 then
				xSql = "SELECT * FROM M_FDB商品情報_品質一般_企業 "
				xSql = xSql & "WHERE 企業CD=" & agstrGyosyaCd
			else
				xSql = "SELECT * FROM M_FDB商品情報_品質一般 "
				xSql = xSql & "WHERE 業者CD=" & agstrGyosyaCd
			end if
			xSql = xSql & " AND メーカーコード='" & Request("wkMakerCd") & "'"
			xSql = xSql & " AND メーカープライベートコード='" & Request("wkMakerPrvCd") & "'"
			xSql = xSql & " AND 共通商品コード='" & Request("wkCmGoodsCd") & "'"	
			xResult = cfMkArraySearchData(xSql,xTemp,xData,false)
			select case xResult
			case SQL_NG			'異常終了
				objConn.RollbackTrans
				call csOutputLogTxt(err.number, "afInsUpdWorkTtoMasterT(crwcommon.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf020")
				exit function	
			case SQL_DATA_NONE	'データ無し
			case SQL_SUCCESS	'データ有り
				ReDim xMastData(ubound(xData,1)-3) '取得Mの後3項目は不要
				for xIdx=0 to ubound(xData,1)-3
					xMastData(xIdx)=xData(xIdx,0)
				next
				'一応チェックのため
				if ubound(xMastData) = ubound(xWKData) then
					for xIdx=0 to ubound(xMastData)
						if not isNull(xMastData(xIdx)) and not isNull(xWKData(xIdx)) then
							if cstr(xMastData(xIdx))<>cstr(xWKData(xIdx)) then
								xInsertFlg = true
								exit for
							end if
						end if
					next
				else
					asDisplayMsg(11)
					exit Function
				end if
			end select	
		end select
	end if

	if xInsertFlg = false then
		'⑩品質詳細
		xSql = "SELECT * FROM WM_FDB商品情報_品質詳細 "
		xSql = xSql & "WHERE SESSIONID = '" & Session.SessionID & "' "
		xSql = xSql & "AND 作成日時 = '" & agstrWkTime & "'"
		xResult = cfMkArraySearchData(xSql,xTemp,xData,false)
		select case xResult
		case SQL_NG			'異常終了
			objConn.RollbackTrans
			call csOutputLogTxt(err.number, "afInsUpdWorkTtoMasterT(crwcommon.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf020")
			exit function	
		case SQL_DATA_NONE	'データ無し
		case SQL_SUCCESS	'データ有り
			ReDim xTempData(ubound(xData,1)-3) '取得WKの後3項目は不要
			for xIdx=0 to ubound(xData,1)-3
				xTempData(xIdx)=xData(xIdx,0)
			next
			ReDim xWKData(ubound(xTempData)-2) '取得WKの頭2項目は不要
			for xIdx=0 to ubound(xWKData)
				xWKData(xIdx)=xTempData(xIdx+2)
			next
			xSql = ""
			if agblTblFlg=1 then
				xSql = "SELECT * FROM M_FDB商品情報_品質詳細_企業 "
				xSql = xSql & "WHERE 企業CD=" & agstrGyosyaCd
			else
				xSql = "SELECT * FROM M_FDB商品情報_品質詳細 "
				xSql = xSql & "WHERE 業者CD=" & agstrGyosyaCd
			end if
			xSql = xSql & " AND メーカーコード='" & Request("wkMakerCd") & "'"
			xSql = xSql & " AND メーカープライベートコード='" & Request("wkMakerPrvCd") & "'"
			xSql = xSql & " AND 共通商品コード='" & Request("wkCmGoodsCd") & "'"
			xResult = cfMkArraySearchData(xSql,xTemp,xData,false)
			select case xResult
			case SQL_NG			'異常終了
				objConn.RollbackTrans
				call csOutputLogTxt(err.number, "afInsUpdWorkTtoMasterT(crwcommon.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf020")
				exit function	
			case SQL_DATA_NONE	'データ無し
			case SQL_SUCCESS	'データ有り
				ReDim xMastData(ubound(xData,1)-3) '取得Mの後3項目は不要
				for xIdx=0 to ubound(xData,1)-3
					xMastData(xIdx)=xData(xIdx,0)
				next
				'一応チェックのため
				if ubound(xMastData) = ubound(xWKData) then
					for xIdx=0 to ubound(xMastData)
						if not isNull(xMastData(xIdx)) and not isNull(xWKData(xIdx)) then
							if cstr(xMastData(xIdx))<>cstr(xWKData(xIdx)) then
								xInsertFlg = true
								exit for
							end if
						end if
					next
				else
					asDisplayMsg(11)
					exit Function
				end if
			end select	
		end select

	end if
	
	if xInsertFlg = false then
		'⑩品質詳細2
		xSql = "SELECT * FROM WM_FDB商品情報_品質詳細2 "
		xSql = xSql & "WHERE SESSIONID = '" & Session.SessionID & "' "
		xSql = xSql & "AND 作成日時 = '" & agstrWkTime & "'"
		xResult = cfMkArraySearchData(xSql,xTemp,xData,false)
		select case xResult
		case SQL_NG			'異常終了
			objConn.RollbackTrans
			call csOutputLogTxt(err.number, "afInsUpdWorkTtoMasterT(crwcommon.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf020")
			exit function	
		case SQL_DATA_NONE	'データ無し
		case SQL_SUCCESS	'データ有り
			ReDim xTempData(ubound(xData,1)-3) '取得WKの後3項目は不要
			for xIdx=0 to ubound(xData,1)-3
				xTempData(xIdx)=xData(xIdx,0)
			next
			ReDim xWKData(ubound(xTempData)-2) '取得WKの頭2項目は不要
			for xIdx=0 to ubound(xWKData)
				xWKData(xIdx)=xTempData(xIdx+2)
			next
			xSql = ""
			if agblTblFlg=1 then
				xSql = "SELECT * FROM M_FDB商品情報_品質詳細2_企業 "
				xSql = xSql & "WHERE 企業CD=" & agstrGyosyaCd
			else
				xSql = "SELECT * FROM M_FDB商品情報_品質詳細2 "
				xSql = xSql & "WHERE 業者CD=" & agstrGyosyaCd
			end if
			xSql = xSql & " AND メーカーコード='" & Request("wkMakerCd") & "'"
			xSql = xSql & " AND メーカープライベートコード='" & Request("wkMakerPrvCd") & "'"
			xSql = xSql & " AND 共通商品コード='" & Request("wkCmGoodsCd") & "'"
			xResult = cfMkArraySearchData(xSql,xTemp,xData,false)
			select case xResult
			case SQL_NG			'異常終了
				objConn.RollbackTrans
				call csOutputLogTxt(err.number, "afInsUpdWorkTtoMasterT(crwcommon.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf020")
				exit function	
			case SQL_DATA_NONE	'データ無し
			case SQL_SUCCESS	'データ有り
				ReDim xMastData(ubound(xData,1)-3) '取得Mの後3項目は不要
				for xIdx=0 to ubound(xData,1)-3
					xMastData(xIdx)=xData(xIdx,0)
				next
				'一応チェックのため
				if ubound(xMastData) = ubound(xWKData) then
					for xIdx=0 to ubound(xMastData)
						if not isNull(xMastData(xIdx)) and not isNull(xWKData(xIdx)) then
							if cstr(xMastData(xIdx))<>cstr(xWKData(xIdx)) then
								xInsertFlg = true
								exit for
							end if
						end if
					next
				else
					asDisplayMsg(11)
					exit Function
				end if
			end select	
		end select

	end if
	
	'⑪内訳情報
    '16_019にてITF、内訳、画像は事前チェックを行わず直接INSERTを行う形に変更

	'⑫画像情報
    '16_019にてITF、内訳、画像は事前チェックを行わず直接INSERTを行う形に変更
	
	if xInsertFlg = false then
		'⑬ASPIT使用期間
		xSql = "SELECT * FROM WM_FDBASPIT使用期間 "
		xSql = xSql & "WHERE SESSIONID = '" & Session.SessionID & "' "
		xSql = xSql & "AND 作成日時 = '" & agstrWkTime & "'"
		xResult = cfMkArraySearchData(xSql,xTemp,xData,false)
		select case xResult
		case SQL_NG			'異常終了
			objConn.RollbackTrans
			call csOutputLogTxt(err.number, "afInsUpdWorkTtoMasterT(crwcommon.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf020")
			exit function	
		case SQL_DATA_NONE	'データ無し
			if agblTblFlg=1 then
				xSql = "INSERT INTO M_FDBASPIT使用期間_企業 "
			else
				xSql = "INSERT INTO M_FDBASPIT使用期間 "
			end if
			xSql = xSql & "SELECT "
			xSql = xSql & "業者CD, メーカーコード, メーカープライベートコード, 共通商品コード, "
			xSql = xSql & "'" & left(agstrWkTime,10) & "', '9999/99/99',添付ファイル備考,添付ファイル,添付ファイル_拡張子, ﾕｰｻﾞID, 更新日付 "
		    xSql = xSql & "FROM WM_FDBASPIT使用期間 WHERE SESSIONID = '" & Session.SessionID & "' "
			xSql = xSql & "AND 作成日時 = '" & agstrWkTime & "'"
			call xDebugLog("crwcommon.asp","afInsUpdWorkTtoMasterT",3,"","","",xSql) '★★★デバッグログ
			objConn.execute xSql
			if err<>0 then
				objConn.RollbackTrans
				call csOutputLogTxt(err.number, "afInsUpdWorkTtoMasterT(crwcommon.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf020")
				call xDebugLog("crwcommon.asp","afInsUpdWorkTtoMasterT",2,"","","",xSql) '★★★デバッグログ
				exit function
			end if
			'L_ﾛｸﾞに登録
			call csInsLog(0,xSql,1,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
		case SQL_SUCCESS	'データ有り
			ReDim xTempData(ubound(xData,1)-3) '取得WKの後3項目は不要
			for xIdx=0 to ubound(xData,1)-3
				xTempData(xIdx)=xData(xIdx,0)
			next
			ReDim xWKData(ubound(xTempData)-2) '取得WKの頭2項目は不要
			for xIdx=0 to ubound(xWKData)
				xWKData(xIdx)=xTempData(xIdx+2)
			next
			xSql = ""
			if agblTblFlg=1 then
				xSql = "SELECT * FROM M_FDBASPIT使用期間_企業 "
				xSql = xSql & "WHERE 企業CD=" & agstrGyosyaCd
			else
				xSql = "SELECT * FROM M_FDBASPIT使用期間 "
				xSql = xSql & "WHERE 業者CD=" & agstrGyosyaCd
			end if
			xSql = xSql & " AND メーカーコード='" & Request("wkMakerCd") & "'"
			xSql = xSql & " AND メーカープライベートコード='" & Request("wkMakerPrvCd") & "'"
			xSql = xSql & " AND 共通商品コード='" & Request("wkCmGoodsCd") & "'"	
			xResult = cfMkArraySearchData(xSql,xTemp,xData,false)
			select case xResult
			case SQL_NG			'異常終了
				objConn.RollbackTrans
				call csOutputLogTxt(err.number, "afInsUpdWorkTtoMasterT(crwcommon.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf020")
				exit function	
			case SQL_DATA_NONE	'データ無し
			case SQL_SUCCESS	'データ有り
				ReDim xMastData(ubound(xData,1)-3) '取得Mの後3項目は不要
				for xIdx=0 to ubound(xData,1)-3
					xMastData(xIdx)=xData(xIdx,0)
				next
				'一応チェックのため
				if ubound(xMastData) = ubound(xWKData) then
					for xIdx=0 to ubound(xMastData)
						if not isNull(xMastData(xIdx)) and not isNull(xWKData(xIdx)) then
							if cstr(xMastData(xIdx))<>cstr(xWKData(xIdx)) then
								xInsertFlg = true
								exit for
							end if
						end if
					next
				else
					asDisplayMsg(11)
					exit Function
				end if
			end select
		end select
	end if

	'⑭ﾒｰｶｰ登録商品
	if xInsertFlg = false then

		if cstr(SESSION("wk_ComType")) = CON_MAKERKBN or agKanrenUserID<>"" then
			xSql = "SELECT * FROM WM_FDBﾒｰｶｰ登録商品_IN "
			xSql = xSql & "WHERE SESSIONID = '" & Session.SessionID & "' "
			xSql = xSql & "AND 作成日時 = '" & agstrWkTime & "'"
			xResult = cfMkArraySearchData(xSql,xTemp,xData,false)
			select case xResult
			case SQL_NG			'異常終了
				objConn.RollbackTrans
				call csOutputLogTxt(err.number, "afInsUpdWorkTtoMasterT(crwcommon.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf020")
				exit function	
			case SQL_DATA_NONE	'データ無し
			case SQL_SUCCESS	'データ有り
				ReDim xTempData(ubound(xData,1)-3) '取得WKの後3項目は不要
				for xIdx=0 to ubound(xData,1)-3
					xTempData(xIdx)=xData(xIdx,0)
				next
				ReDim xWKData(ubound(xTempData)-2) '取得WKの頭2項目は不要
				for xIdx=0 to ubound(xWKData)
					xWKData(xIdx)=xTempData(xIdx+2)
				next
				xSql = ""
				xSql = "SELECT * FROM M_FDBﾒｰｶｰ登録商品_IN "
				xSql = xSql & "WHERE ASPITﾒｰｶｰCD=" & agAspitMakerCD
				xSql = xSql & " AND メーカーコード='" & Request("wkMakerCd") & "'"
				xSql = xSql & " AND メーカープライベートコード='" & Request("wkMakerPrvCd") & "'"
				xSql = xSql & " AND 共通商品コード='" & Request("wkCmGoodsCd") & "'"	
				xResult = cfMkArraySearchData(xSql,xTemp,xData,false)
				select case xResult
				case SQL_NG			'異常終了
					objConn.RollbackTrans
					call csOutputLogTxt(err.number, "afInsUpdWorkTtoMasterT(crwcommon.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf020")
					exit function	
				case SQL_DATA_NONE	'データ無し
				case SQL_SUCCESS	'データ有り
					ReDim xMastData(ubound(xData,1)-3) '取得Mの後3項目は不要
					for xIdx=0 to ubound(xData,1)-3
						xMastData(xIdx)=xData(xIdx,0)
					next
					'一応チェックのため
					if ubound(xMastData) = ubound(xWKData) then
						for xIdx=0 to ubound(xMastData)
							if not isNull(xMastData(xIdx)) and not isNull(xWKData(xIdx)) then
								if cstr(xMastData(xIdx))<>cstr(xWKData(xIdx)) then
									xInsertFlg = true
									exit for
								end if
							end if
						next
					else
						asDisplayMsg(11)
						exit Function
					end if
				end select	
			end select
		end if
	end if
	
	'⑮FDB公開商品
	if xInsertFlg = false then
		if cstr(SESSION("wk_ComType")) = CON_MAKERKBN or agKanrenUserID<>"" then
			xSql = "SELECT * FROM WM_FDB公開商品設定 "
			xSql = xSql & "WHERE SESSIONID = '" & Session.SessionID & "' "
			xSql = xSql & "AND 作成日時 = '" & agstrWkTime & "'"
			xResult = cfMkArraySearchData(xSql,xTemp,xData,false)
			select case xResult
			case SQL_NG			'異常終了
				objConn.RollbackTrans
				call csOutputLogTxt(err.number, "afInsUpdWorkTtoMasterT(crwcommon.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf020")
				exit function	
			case SQL_DATA_NONE	'データ無し
				xSql = ""
				xSql = "DELETE FROM M_FDB公開商品設定 "
				if cstr(SESSION("wk_ComType")) = CON_MAKERKBN then
					xSql = xSql & " WHERE 業者CD=0 AND 企業CD=0 " 'メーカーのときは企業全体設定のみ削除
				else
					xSql = xSql & " WHERE 業者CD=0 " '業者のときは企業設定を全部削除
				end if
				xSql = xSql & " AND メーカーコード='" & Request("wkMakerCd") & "'"
				xSql = xSql & " AND メーカープライベートコード='" & Request("wkMakerPrvCd") & "'"
				xSql = xSql & " AND 共通商品コード='" & Request("wkCmGoodsCd") & "'"
				call xDebugLog("crwcommon.asp","afInsUpdWorkTtoMasterT",3,Request("wkMakerCd"),Request("wkMakerPrvCd"),Request("wkCmGoodsCd"),xSql) '★★★デバッグログ
				objConn.execute xSql
				if err<>0 then
					objConn.RollbackTrans
					call csOutputLogTxt(err.number, "afInsUpdWorkTtoMasterT(crwcommon.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf020")
					call xDebugLog("crwcommon.asp","afInsUpdWorkTtoMasterT",2,Request("wkMakerCd"),Request("wkMakerPrvCd"),Request("wkCmGoodsCd"),xSql) '★★★デバッグログ
					exit function
				end if
			case SQL_SUCCESS	'データ有り
				ReDim xTempData(ubound(xData,1)-3) '取得WKの後3項目は不要
				for xIdx=0 to ubound(xData,1)-3
					xTempData(xIdx)=xData(xIdx,0)
				next
				ReDim xWKData(ubound(xTempData)-2) '取得WKの頭2項目は不要
				for xIdx=0 to ubound(xWKData)
					xWKData(xIdx)=xTempData(xIdx+2)
				next
				xSql = ""
				xSql = "SELECT * FROM M_FDB公開商品設定 "
				if cstr(SESSION("wk_ComType")) = CON_MAKERKBN then
					xSql = xSql & " WHERE 業者CD=0 AND 企業CD=0 " 'メーカーのときは企業全体設定のみ取得
				else
					xSql = xSql & " WHERE 業者CD=0 " '業者のときは企業設定を全部取得
				end if
				xSql = xSql & " AND メーカーコード='" & Request("wkMakerCd") & "'"
				xSql = xSql & " AND メーカープライベートコード='" & Request("wkMakerPrvCd") & "'"
				xSql = xSql & " AND 共通商品コード='" & Request("wkCmGoodsCd") & "'"	
				xResult = cfMkArraySearchData(xSql,xTemp,xData,false)
				select case xResult
				case SQL_NG			'異常終了
					objConn.RollbackTrans
					call csOutputLogTxt(err.number, "afInsUpdWorkTtoMasterT(crwcommon.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf020")
					exit function	
				case SQL_DATA_NONE	'データ無し
				case SQL_SUCCESS	'データ有り
					ReDim xMastData(ubound(xData,1)-3) '取得Mの後3項目は不要
					for xIdx=0 to ubound(xData,1)-3
						xMastData(xIdx)=xData(xIdx,0)
					next
					'一応チェックのため
					if ubound(xMastData) = ubound(xWKData) then
						for xIdx=0 to ubound(xMastData)
							if not isNull(xMastData(xIdx)) and not isNull(xWKData(xIdx)) then
								if cstr(xMastData(xIdx))<>cstr(xWKData(xIdx)) then
									xInsertFlg = true
									exit for
								end if
							end if
						next
					else
						asDisplayMsg(11)
						exit Function
					end if
				end select	
			end select	
		end if
	end if
	
	if xInsertFlg = true then
		if afInsertRireki() then
		'履歴登録失敗
		else
			asDisplayMsg(11)
			exit Function
		end if
	end if

    '判定無しで直接INSERTに行くテーブルはこちら	
	if afInsertRireki_Must() then
	'履歴登録失敗
	else
		asDisplayMsg(11)
		exit Function
	end if

    '履歴削除
    call asDeleteRireki()
		
	'■■■削除対象のTMPのキーを取得
	xSql = "SELECT 業者CD,企業CD,メーカーコード,メーカープライベートコード,共通商品コード,TMP作成日時 "
	xSql = xSql & "FROM WM_FDB一時保存情報 "
	xSql = xSql & "WHERE SESSIONID = '" & Session.SessionID & "' "
	xSql = xSql & "AND 作成日時 = '" & agstrWkTime & "'"
	xResult = cfMkArraySearchData(xSql,xTmpDeleteCount,xTmpDelete,false)
	select case xResult
	case SQL_NG			'異常終了
		objConn.RollbackTrans
		call csOutputLogTxt(err.number, "afInsUpdWorkTtoMasterT(crwcommon.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf020")
		exit function
	end select

	'①商品基本
	xSql = "SELECT * FROM WM_FDB商品情報_商品基本他 "
	xSql = xSql & "WHERE SESSIONID = '" & Session.SessionID & "' "
	xSql = xSql & "AND 作成日時 = '" & agstrWkTime & "'"
	xResult = cfMkArraySearchData(xSql,xTemp,xData,false)
	select case xResult
	case SQL_NG			'異常終了
		objConn.RollbackTrans
		call csOutputLogTxt(err.number, "afInsUpdWorkTtoMasterT(crwcommon.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf020")
		exit function	
	case SQL_DATA_NONE	'データ無し
	case SQL_SUCCESS	'データ有り
		'TMP Delete
		if xTmpDeleteCount > 0 then
			xSql = "DELETE FROM TMP_FDB商品情報_商品基本他 "
			xSql = xSql & "WHERE 業者CD=" & xTmpDelete(0,0)
			xSql = xSql & "  AND 企業CD=" & xTmpDelete(1,0)
			xSql = xSql & "  AND メーカーコード='" & xTmpDelete(2,0) & "'"
			xSql = xSql & "  AND メーカープライベートコード='" & xTmpDelete(3,0) & "'"
			xSql = xSql & "  AND 共通商品コード='" & xTmpDelete(4,0) & "'"
			xSql = xSql & "  AND 作成日時='" & xTmpDelete(5,0) & "'"
			call xDebugLog("crwcommon.asp","afInsUpdWorkTtoMasterT",3,Request("wkMakerCd"),Request("wkMakerPrvCd"),Request("wkCmGoodsCd"),xSql) '★★★デバッグログ
			objConn.execute xSql
			Response.Write err.description
			if err<>0 then
				objConn.RollbackTrans
				call csOutputLogTxt(err.number, "afInsUpdWorkTtoMasterT(crwcommon.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf020")
				exit function
			end if
		end if
		'いったんDelete
		xSql = ""
		if agblTblFlg=1 then
			xSql = "DELETE FROM M_FDB商品情報_商品基本他_企業 "
			xSql = xSql & "WHERE 企業CD=" & agstrGyosyaCd
		else
			xSql = "DELETE FROM M_FDB商品情報_商品基本他 "
			xSql = xSql & "WHERE 業者CD=" & agstrGyosyaCd
		end if	
		xSql = xSql & " AND メーカーコード='" & Request("wkMakerCd") & "'"
		xSql = xSql & " AND メーカープライベートコード='" & Request("wkMakerPrvCd") & "'"
		xSql = xSql & " AND 共通商品コード='" & Request("wkCmGoodsCd") & "'"
		call xDebugLog("crwcommon.asp","afInsUpdWorkTtoMasterT",3,Request("wkMakerCd"),Request("wkMakerPrvCd"),Request("wkCmGoodsCd"),xSql) '★★★デバッグログ
		objConn.execute xSql
		if err<>0 then
			objConn.RollbackTrans
			call csOutputLogTxt(err.number, "afInsUpdWorkTtoMasterT(crwcommon.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf020")
			call xDebugLog("crwcommon.asp","afInsUpdWorkTtoMasterT",2,Request("wkMakerCd"),Request("wkMakerPrvCd"),Request("wkCmGoodsCd"),xSql) '★★★デバッグログ
			exit function
		end if
		xSql = ""
		if agblTblFlg=1 then
			xSql = "INSERT INTO M_FDB商品情報_商品基本他_企業 "
		else
			xSql = "INSERT INTO M_FDB商品情報_商品基本他 "
		end if
		xSql = xSql & "SELECT 業者CD,メーカーコード,メーカープライベートコード,共通商品コード,"
		xSql = xSql & "メーカーコード区分, 情報提供者ＧＬＮ, 情報受領者ＧＬＮ, [メーカーコード（代表メーカーコード）], ＧＴＩＮ, 次下位層ＧＴＩＮ, 次下位層アイテム数," 
		xSql = xSql & "最下位層ＧＴＩＮ, 以前のＧＴＩＮ, [ＪＩＣＦＳコード（標準分類）], [GPC（グローバル商品分類コード）], 同一JAN存在数, "
		xSql = xSql & "商品コード種別, ソースマーキングの有無, [標準・短縮識別区分], [単品（個装）・集合包装識別区分], 内訳レコードの有無区分," 
		xSql = xSql & "内訳レコード登録完了フラグ, 商品種別識別区分, [単品（個装）入数], 内容量, 内容量単位コード, "
		xSql = xSql & "[容器形態コード（内容物容器形態）], [容器形態コード（外装容器形態）], 保存時温度帯区分, [保存時最高温度（℃）（メーカー）], "
		xSql = xSql & "[保存時最低温度（℃）（メーカー）], [賞味・消費区分], 品質保証期間値, 品質保証期間単位コード, [商品サイズ＜幅＞], "
		xSql = xSql & "[商品サイズ＜高さ＞], [商品サイズ＜奥行＞], 商品サイズ単位, 総重量, 総重量単位コード, 固形量, 固形量単位コード, 容積," 
		xSql = xSql & "[商品特徴（フル）], [商品特徴（概要）], [商品特徴（短）], 輸入国産区分, 登録内容区分, 関連商品区分, 関連商品共通商品コード," 
		xSql = xSql & "関連商品プライベートコード, [PB/NB分類コード], 販売エリア, 販売チャンネル, 内訳商品数, "
		xSql = xSql & "[内包商品コード（プライベートコード）], [内包商品コード（共通商品コード）], [メーカー出荷単位（商品情報）]," 
		xSql = xSql & "店頭販売単位フラグ, 物流単位フラグ, 決済単位フラグ, 販売対象国コード, 販売対象地域コード, [定貫/不定貫フラグ], ＣＦ投入量," 
		xSql = xSql & "[取り扱い注意（危険物等）区分], 基本情報の更新日, メーカー発売日, メーカー終売日, 新規登録日付, 最新変更日付, 削除日付, "
		xSql = xSql & "情報公開可能年月日, [メーカー名（正式メーカー名）], [メーカー名（正式メーカーカナ名）], [商品名－短縮メーカー名], "
		xSql = xSql & "[商品カナ名－短縮メーカー名], メーカー正式商品名, [メーカー正式商品名（カナ）], [商品名（漢字）], [商品名・長], [商品名・短]," 
		xSql = xSql & "[商品カナ名・長], [商品カナ名・短], レシート名, [ブランド名（漢字）], [ブランド名（カナ）], [サブブランド名（漢字）], "
'2014/05/08 Upd Start
'		xSql = xSql & "商品グループ, 変更内容, [IF/DB登録許可区分], ﾚｺｰﾄﾞ連番, [登録・更新・削除区分], ﾕｰｻﾞID, 更新日付 "
		xSql = xSql & "商品グループ, 変更内容, [IF/DB登録許可区分], ﾚｺｰﾄﾞ連番, [登録・更新・削除区分], 荷姿規格, ﾕｰｻﾞID, 更新日付 "
'2014/05/08 Upd End
		xSql = xSql & "FROM WM_FDB商品情報_商品基本他 WHERE SESSIONID = '" & Session.SessionID & "' "
		xSql = xSql & "AND 作成日時 = '" & agstrWkTime & "'"
		call xDebugLog("crwcommon.asp","afInsUpdWorkTtoMasterT",3,"","","",xSql) '★★★デバッグログ
		objConn.execute xSql
		if err<>0 then
			objConn.RollbackTrans
			call csOutputLogTxt(err.number, "afInsUpdWorkTtoMasterT(crwcommon.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf020")
			call xDebugLog("crwcommon.asp","afInsUpdWorkTtoMasterT",2,"","","",xSql) '★★★デバッグログ
			exit function
		end if
		'L_ﾛｸﾞに登録
		call csInsLog(0,xSql,1,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
	end select
	'②ITF情報
	xSql = "SELECT * FROM WM_FDBITF情報 "
	xSql = xSql & "WHERE SESSIONID = '" & Session.SessionID & "' "
	xSql = xSql & "AND 作成日時 = '" & agstrWkTime & "'"
	xResult = cfMkArraySearchData(xSql,xTemp,xData,false)
	select case xResult
	case SQL_NG			'異常終了
		objConn.RollbackTrans
		call csOutputLogTxt(err.number, "afInsUpdWorkTtoMasterT(crwcommon.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf020")
		exit function	
	case SQL_DATA_NONE	'データ無し
'食の安心二次対応 Start
		if xTmpDeleteCount > 0 then
			xSql = "DELETE FROM TMP_FDBITF情報 "
			xSql = xSql & "WHERE 業者CD=" & xTmpDelete(0,0)
			xSql = xSql & "  AND 企業CD=" & xTmpDelete(1,0)
			xSql = xSql & "  AND メーカーコード='" & xTmpDelete(2,0) & "'"
			xSql = xSql & "  AND メーカープライベートコード='" & xTmpDelete(3,0) & "'"
			xSql = xSql & "  AND 共通商品コード='" & xTmpDelete(4,0) & "'"
			xSql = xSql & "  AND 作成日時='" & xTmpDelete(5,0) & "'"
			call xDebugLog("crwcommon.asp","afInsUpdWorkTtoMasterT",3,Request("wkMakerCd"),Request("wkMakerPrvCd"),Request("wkCmGoodsCd"),xSql) '★★★デバッグログ
			objConn.execute xSql
			Response.Write err.description
			if err<>0 then
				objConn.RollbackTrans
				call csOutputLogTxt(err.number, "afInsUpdWorkTtoMasterT(crwcommon.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf020")
				exit function
			end if
		end if
		'いったんDelete
		xSql = ""
		if agblTblFlg=1 then
			xSql = "DELETE FROM M_FDBITF情報_企業 "
			xSql = xSql & "WHERE 企業CD=" & agstrGyosyaCd
		else
			xSql = "DELETE FROM M_FDBITF情報 "
			xSql = xSql & "WHERE 業者CD=" & agstrGyosyaCd
		end if
		xSql = xSql & " AND メーカーコード='" & Request("wkMakerCd") & "'"
		xSql = xSql & " AND メーカープライベートコード='" & Request("wkMakerPrvCd") & "'"
		xSql = xSql & " AND 共通商品コード='" & Request("wkCmGoodsCd") & "'"
		call xDebugLog("crwcommon.asp","afInsUpdWorkTtoMasterT",3,Request("wkMakerCd"),Request("wkMakerPrvCd"),Request("wkCmGoodsCd"),xSql) '★★★デバッグログ
		objConn.execute xSql
		if err<>0 then
			objConn.RollbackTrans
			call csOutputLogTxt(err.number, "afInsUpdWorkTtoMasterT(crwcommon.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf020")
			call xDebugLog("crwcommon.asp","afInsUpdWorkTtoMasterT",2,Request("wkMakerCd"),Request("wkMakerPrvCd"),Request("wkCmGoodsCd"),xSql) '★★★デバッグログ
			exit function
		end if
'食の安心二次対応 End
	case SQL_SUCCESS	'データ有り
		'TMP Delete
		if xTmpDeleteCount > 0 then
			xSql = "DELETE FROM TMP_FDBITF情報 "
			xSql = xSql & "WHERE 業者CD=" & xTmpDelete(0,0)
			xSql = xSql & "  AND 企業CD=" & xTmpDelete(1,0)
			xSql = xSql & "  AND メーカーコード='" & xTmpDelete(2,0) & "'"
			xSql = xSql & "  AND メーカープライベートコード='" & xTmpDelete(3,0) & "'"
			xSql = xSql & "  AND 共通商品コード='" & xTmpDelete(4,0) & "'"
			xSql = xSql & "  AND 作成日時='" & xTmpDelete(5,0) & "'"
			call xDebugLog("crwcommon.asp","afInsUpdWorkTtoMasterT",3,Request("wkMakerCd"),Request("wkMakerPrvCd"),Request("wkCmGoodsCd"),xSql) '★★★デバッグログ
			objConn.execute xSql
			Response.Write err.description
			if err<>0 then
				objConn.RollbackTrans
				call csOutputLogTxt(err.number, "afInsUpdWorkTtoMasterT(crwcommon.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf020")
				exit function
			end if
		end if
		'いったんDelete
		xSql = ""
		if agblTblFlg=1 then
			xSql = "DELETE FROM M_FDBITF情報_企業 "
			xSql = xSql & "WHERE 企業CD=" & agstrGyosyaCd
		else
			xSql = "DELETE FROM M_FDBITF情報 "
			xSql = xSql & "WHERE 業者CD=" & agstrGyosyaCd
		end if
		xSql = xSql & " AND メーカーコード='" & Request("wkMakerCd") & "'"
		xSql = xSql & " AND メーカープライベートコード='" & Request("wkMakerPrvCd") & "'"
		xSql = xSql & " AND 共通商品コード='" & Request("wkCmGoodsCd") & "'"
		call xDebugLog("crwcommon.asp","afInsUpdWorkTtoMasterT",3,Request("wkMakerCd"),Request("wkMakerPrvCd"),Request("wkCmGoodsCd"),xSql) '★★★デバッグログ
		objConn.execute xSql
		if err<>0 then
			objConn.RollbackTrans
			call csOutputLogTxt(err.number, "afInsUpdWorkTtoMasterT(crwcommon.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf020")
			call xDebugLog("crwcommon.asp","afInsUpdWorkTtoMasterT",2,Request("wkMakerCd"),Request("wkMakerPrvCd"),Request("wkCmGoodsCd"),xSql) '★★★デバッグログ
			exit function
		end if
		if agblTblFlg=1 then
			xSql = "INSERT INTO M_FDBITF情報_企業 "
		else
			xSql = "INSERT INTO M_FDBITF情報 "
		end if
		xSql = xSql & "SELECT "
		xSql = xSql & "業者CD, ITFコード, メーカーコード区分, メーカーコード, メーカープライベートコード, 共通商品コード, ＳＤＰコード, "
		xSql = xSql & "[ＪＡＮ＋荷姿], ＩＴＦコード識別区分, ソースマーキングの有無, 酒類識別区分, [メーカー正式商品名（カナ）], [商品名・長]," 
		xSql = xSql & "[商品カナ名・長], [商品名・短], メーカー希望小売価格, 新価格, 希望小売価格切替日付, 新価格適用日, 空容器保証金単価, "
		xSql = xSql & "空瓶保証金単価, 空容器保証金単価切替日, 請求書表示入数, [パック（中装）ＧＴＩＮ], [パック（中装）次下位層ＧＴＩＮ], "
		xSql = xSql & "[パック（中装）単品入数], [パック（中装）サイズ（縦）], [パック（中装）サイズ（横）], [パック（中装）サイズ（高さ）],"
		xSql = xSql & "[パック（中装）包装区分], [パック（中装）重量], [パック（中装）容積], [パック（中装）プライベートコード]," 
		xSql = xSql & "[パック（中装）共通商品コード], [パック（中装）旧ＧＴＩＮ], [パック（中装）旧共通商品コード], "
		xSql = xSql & "[パック（中装）メーカー出荷単位], [パック（中装）印字フラグ], [ケース（外装）ＧＴＩＮ], [ケース（外装）次下位層ＧＴＩＮ]," 
		xSql = xSql & "[ケース（外装）単品入数], [ケース（外装）サイズ（縦）], [ケース（外装）サイズ（横）], [ケース（外装）サイズ（高さ）]," 
		xSql = xSql & "[ケース（外装）重量], [ケース（外装）容積], [ケース（外装）プライベートコード], [ケース（外装）共通商品コード], "
		xSql = xSql & "[ケース（外装）旧ＧＴＩＮ], [ケース（外装）旧共通商品コード], [ケース（外装）メーカー出荷単位], [ケース（外装）印字フラグ]," 
		xSql = xSql & "[梱（バンド掛・半裁品）ＧＴＩＮ], [梱（バンド掛・半裁品）次下位層ＧＴＩＮ], [梱（バンド掛・半裁品）単品入数], "
		xSql = xSql & "[梱（バンド掛・半裁品）サイズ（縦）], [梱（バンド掛・半裁品）サイズ（横）], [梱（バンド掛・半裁品）サイズ（高さ）]," 
		xSql = xSql & "[梱（バンド掛・半裁品）重量], [梱（バンド掛・半裁品）容積], [梱（バンド掛・半裁品）プライベートコード], "
		xSql = xSql & "[梱（バンド掛・半裁品）共通商品コード], [梱（バンド掛・半裁品）旧ＧＴＩＮ], [梱（バンド掛・半裁品）旧共通商品コード], "
		xSql = xSql & "[梱（バンド掛・半裁品）メーカー出荷単位], [梱（バンド掛・半裁品）印字フラグ], [バンド掛・半裁品区分], パレットＧＴＩＮ," 
		xSql = xSql & "パレット次下位層ＧＴＩＮ, パレット単品入数, [パレットサイズ（縦）], [パレットサイズ（横）], [パレットサイズ（高さ）]," 
		xSql = xSql & "パレット重量, パレット容積, パレットプライベートコード, パレット旧ＧＴＩＮ, [使用パレットサイズ－縦], "
		xSql = xSql & "[使用パレットサイズ－横], 使用パレット種類, パレット段数, ハイ組み, メーカーパレット才数, パレット当たり積載数量," 
		xSql = xSql & "パレットメーカー出荷単位, パレット印字フラグ, 新規登録日付, 最新変更日付, 削除日付, 情報公開可能年月日, "
		xSql = xSql & "[単品（個装）プライベートコード], [単品（個装）共通商品コード], レコード連番, [登録・更新・削除区分], ﾕｰｻﾞID, 更新日付 "
		xSql = xSql & "FROM WM_FDBITF情報 WHERE SESSIONID = '" & Session.SessionID & "' "
		xSql = xSql & "AND 作成日時 = '" & agstrWkTime & "'"
		call xDebugLog("crwcommon.asp","afInsUpdWorkTtoMasterT",3,"","","",xSql) '★★★デバッグログ
		objConn.execute xSql
		if err<>0 then
			objConn.RollbackTrans
			call csOutputLogTxt(err.number, "afInsUpdWorkTtoMasterT(crwcommon.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf020")
			call xDebugLog("crwcommon.asp","afInsUpdWorkTtoMasterT",2,"","","",xSql) '★★★デバッグログ
			exit function
		end if
		'L_ﾛｸﾞに登録
		call csInsLog(0,xSql,1,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
	end select
	
	'③ｱﾚﾙｹﾞﾝ他
	xSql = "SELECT * FROM WM_FDB商品情報_ｱﾚﾙｹﾞﾝ他 "
	xSql = xSql & "WHERE SESSIONID = '" & Session.SessionID & "' "
	xSql = xSql & "AND 作成日時 = '" & agstrWkTime & "'"
	xResult = cfMkArraySearchData(xSql,xTemp,xData,false)
	select case xResult
	case SQL_NG			'異常終了
		objConn.RollbackTrans
		call csOutputLogTxt(err.number, "afInsUpdWorkTtoMasterT(crwcommon.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf020")
		exit function	
	case SQL_DATA_NONE	'データ無し
	case SQL_SUCCESS	'データ有り
		'TMP Delete
		if xTmpDeleteCount > 0 then
			xSql = "DELETE FROM TMP_FDB商品情報_ｱﾚﾙｹﾞﾝ他 "
			xSql = xSql & "WHERE 業者CD=" & xTmpDelete(0,0)
			xSql = xSql & "  AND 企業CD=" & xTmpDelete(1,0)
			xSql = xSql & "  AND メーカーコード='" & xTmpDelete(2,0) & "'"
			xSql = xSql & "  AND メーカープライベートコード='" & xTmpDelete(3,0) & "'"
			xSql = xSql & "  AND 共通商品コード='" & xTmpDelete(4,0) & "'"
			xSql = xSql & "  AND 作成日時='" & xTmpDelete(5,0) & "'"
			call xDebugLog("crwcommon.asp","afInsUpdWorkTtoMasterT",3,Request("wkMakerCd"),Request("wkMakerPrvCd"),Request("wkCmGoodsCd"),xSql) '★★★デバッグログ
			objConn.execute xSql
			Response.Write err.description
			if err<>0 then
				objConn.RollbackTrans
				call csOutputLogTxt(err.number, "afInsUpdWorkTtoMasterT(crwcommon.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf020")
				exit function
			end if
		end if
		'いったんDelete
		xSql = ""
		if agblTblFlg=1 then
			xSql = "DELETE FROM M_FDB商品情報_ｱﾚﾙｹﾞﾝ他_企業 "
			xSql = xSql & "WHERE 企業CD=" & agstrGyosyaCd
		else
			xSql = "DELETE FROM M_FDB商品情報_ｱﾚﾙｹﾞﾝ他 "
			xSql = xSql & "WHERE 業者CD=" & agstrGyosyaCd
		end if
		xSql = xSql & " AND メーカーコード='" & Request("wkMakerCd") & "'"
		xSql = xSql & " AND メーカープライベートコード='" & Request("wkMakerPrvCd") & "'"
		xSql = xSql & " AND 共通商品コード='" & Request("wkCmGoodsCd") & "'"
		call xDebugLog("crwcommon.asp","afInsUpdWorkTtoMasterT",3,Request("wkMakerCd"),Request("wkMakerPrvCd"),Request("wkCmGoodsCd"),xSql) '★★★デバッグログ
		objConn.execute xSql
		if err<>0 then
			objConn.RollbackTrans
			call csOutputLogTxt(err.number, "afInsUpdWorkTtoMasterT(crwcommon.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf020")
			call xDebugLog("crwcommon.asp","afInsUpdWorkTtoMasterT",2,Request("wkMakerCd"),Request("wkMakerPrvCd"),Request("wkCmGoodsCd"),xSql) '★★★デバッグログ
			exit function
		end if
		if agblTblFlg=1 then
			xSql = "INSERT INTO M_FDB商品情報_ｱﾚﾙｹﾞﾝ他_企業 "
		else
			xSql = "INSERT INTO M_FDB商品情報_ｱﾚﾙｹﾞﾝ他 "
		end if
		xSql = xSql & "SELECT "
		xSql = xSql & "業者CD, メーカーコード, メーカープライベートコード, 共通商品コード, [アレルギー物質：小麦], [アレルギー物質：そば], "
		xSql = xSql & "[アレルギー物質：卵], [アレルギー物質：乳], [アレルギー物質：落花生], 推奨以下のアレルギー物質確認実施, "
		xSql = xSql & "[アレルギー物質：あわび], [アレルギー物質：いか], [アレルギー物質：いくら], [アレルギー物質：えび], "
		xSql = xSql & "[アレルギー物質：オレンジ], [アレルギー物質：かに], [アレルギー物質：キウイフルーツ], [アレルギー物質：牛肉]," 
		xSql = xSql & "[アレルギー物質：くるみ], [アレルギー物質：さけ], [アレルギー物質：さば], [アレルギー物質：大豆], [アレルギー物質：鶏肉]," 
		xSql = xSql & "[アレルギー物質：豚肉], [アレルギー物質：まつたけ], [アレルギー物質：もも], [アレルギー物質：やまいも], "
		xSql = xSql & "[アレルギー物質：りんご], [アレルギー物質：ゼラチン], [アレルギー物質：バナナ], [アレルギー物質：魚介類]," 
		xSql = xSql & "主原料の遺伝子組み換え区分, 主原料の遺伝子組み換え表示の有無, 主原料の遺伝子組み換え義務表示, "
		xSql = xSql & "[アレルギー物質：カシューナッツ], [アレルギー物質：ごま], ﾕｰｻﾞID, 更新日付 "
		xSql = xSql & "FROM WM_FDB商品情報_ｱﾚﾙｹﾞﾝ他 WHERE SESSIONID = '" & Session.SessionID & "' "
		xSql = xSql & "AND 作成日時 = '" & agstrWkTime & "'"
		call xDebugLog("crwcommon.asp","afInsUpdWorkTtoMasterT",3,"","","",xSql) '★★★デバッグログ
		objConn.execute xSql
		if err<>0 then
			objConn.RollbackTrans
			call csOutputLogTxt(err.number, "afInsUpdWorkTtoMasterT(crwcommon.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf020")
			call xDebugLog("crwcommon.asp","afInsUpdWorkTtoMasterT",2,"","","",xSql) '★★★デバッグログ
			exit function
		end if
		'L_ﾛｸﾞに登録
		call csInsLog(0,xSql,1,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
	end select
	
	'③’ｱﾚﾙｹﾞﾝ他_特定ﾕｰｻﾞ専用
	xSql = "SELECT * FROM WM_FDB商品情報_ｱﾚﾙｹﾞﾝ他 "
	xSql = xSql & "WHERE SESSIONID = '" & Session.SessionID & "' "
	xSql = xSql & "AND 作成日時 = '" & agstrWkTime & "'"
	xSql = xSql & "AND EXISTS"
	xSql = xSql & "    (SELECT *"
	xSql = xSql & "       FROM MNT_FDB特定ﾕｰｻﾞ"
	xSql = xSql & "      WHERE 利用者区分 = " & CStr(SESSION("wk_ComType"))
	xSql = xSql & "        AND 企業CD = " & CStr(SESSION("wk_ComCD"))
	xSql = xSql & "    )"
	xResult = cfMkArraySearchData(xSql,xTemp,xData,false)
	select case xResult
	case SQL_NG			'異常終了
		objConn.RollbackTrans
		call csOutputLogTxt(err.number, "afInsUpdWorkTtoMasterT(crwcommon.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf020")
		exit function	
	case SQL_DATA_NONE	'データ無し
	case SQL_SUCCESS	'データ有り
		'TMP Delete
		if xTmpDeleteCount > 0 then
			xSql = "DELETE FROM TMP_FDB商品情報_ｱﾚﾙｹﾞﾝ他 "
			xSql = xSql & "WHERE 業者CD=" & xTmpDelete(0,0)
			xSql = xSql & "  AND 企業CD=" & xTmpDelete(1,0)
			xSql = xSql & "  AND メーカーコード='" & xTmpDelete(2,0) & "'"
			xSql = xSql & "  AND メーカープライベートコード='" & xTmpDelete(3,0) & "'"
			xSql = xSql & "  AND 共通商品コード='" & xTmpDelete(4,0) & "'"
			xSql = xSql & "  AND 作成日時='" & xTmpDelete(5,0) & "'"
			call xDebugLog("crwcommon.asp","afInsUpdWorkTtoMasterT",3,Request("wkMakerCd"),Request("wkMakerPrvCd"),Request("wkCmGoodsCd"),xSql) '★★★デバッグログ
			objConn.execute xSql
			Response.Write err.description
			if err<>0 then
				objConn.RollbackTrans
				call csOutputLogTxt(err.number, "afInsUpdWorkTtoMasterT(crwcommon.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf020")
				exit function
			end if
		end if
		'いったんDelete
		xSql = ""
		if agblTblFlg=1 then
			xSql = "DELETE FROM M_FDB商品情報_ｱﾚﾙｹﾞﾝ他_特定ﾕｰｻﾞ専用_企業 "
			xSql = xSql & "WHERE 企業CD=" & agstrGyosyaCd
		else
			xSql = "DELETE FROM M_FDB商品情報_ｱﾚﾙｹﾞﾝ他_特定ﾕｰｻﾞ専用 "
			xSql = xSql & "WHERE 業者CD=" & agstrGyosyaCd
		end if
		xSql = xSql & " AND メーカーコード='" & Request("wkMakerCd") & "'"
		xSql = xSql & " AND メーカープライベートコード='" & Request("wkMakerPrvCd") & "'"
		xSql = xSql & " AND 共通商品コード='" & Request("wkCmGoodsCd") & "'"
		call xDebugLog("crwcommon.asp","afInsUpdWorkTtoMasterT",3,Request("wkMakerCd"),Request("wkMakerPrvCd"),Request("wkCmGoodsCd"),xSql) '★★★デバッグログ
		objConn.execute xSql
		if err<>0 then
			objConn.RollbackTrans
			call csOutputLogTxt(err.number, "afInsUpdWorkTtoMasterT(crwcommon.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf020")
			call xDebugLog("crwcommon.asp","afInsUpdWorkTtoMasterT",2,Request("wkMakerCd"),Request("wkMakerPrvCd"),Request("wkCmGoodsCd"),xSql) '★★★デバッグログ
			exit function
		end if
		if agblTblFlg=1 then
			xSql = "INSERT INTO M_FDB商品情報_ｱﾚﾙｹﾞﾝ他_特定ﾕｰｻﾞ専用_企業 "
		else
			xSql = "INSERT INTO M_FDB商品情報_ｱﾚﾙｹﾞﾝ他_特定ﾕｰｻﾞ専用 "
		end if
		xSql = xSql & "SELECT "
		xSql = xSql & "業者CD, メーカーコード, メーカープライベートコード, 共通商品コード, [アレルギー物質：アーモンド], ﾕｰｻﾞID, 更新日付 "
		xSql = xSql & "FROM WM_FDB商品情報_ｱﾚﾙｹﾞﾝ他 WHERE SESSIONID = '" & Session.SessionID & "' "
		xSql = xSql & "AND 作成日時 = '" & agstrWkTime & "'"
		call xDebugLog("crwcommon.asp","afInsUpdWorkTtoMasterT",3,"","","",xSql) '★★★デバッグログ
		objConn.execute xSql
		if err<>0 then
			objConn.RollbackTrans
			call csOutputLogTxt(err.number, "afInsUpdWorkTtoMasterT(crwcommon.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf020")
			call xDebugLog("crwcommon.asp","afInsUpdWorkTtoMasterT",2,"","","",xSql) '★★★デバッグログ
			exit function
		end if
		'L_ﾛｸﾞに登録
		call csInsLog(0,xSql,1,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
	end select
	
	'④価格他
	xSql = "SELECT * FROM WM_FDB商品情報_価格他 "
	xSql = xSql & "WHERE SESSIONID = '" & Session.SessionID & "' "
	xSql = xSql & "AND 作成日時 = '" & agstrWkTime & "'"
	xResult = cfMkArraySearchData(xSql,xTemp,xData,false)
	select case xResult
	case SQL_NG			'異常終了
		objConn.RollbackTrans
		call csOutputLogTxt(err.number, "afInsUpdWorkTtoMasterT(crwcommon.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf020")
		exit function	
	case SQL_DATA_NONE	'データ無し
	case SQL_SUCCESS	'データ有り
		'TMP Delete
		if xTmpDeleteCount > 0 then
			xSql = "DELETE FROM TMP_FDB商品情報_価格他 "
			xSql = xSql & "WHERE 業者CD=" & xTmpDelete(0,0)
			xSql = xSql & "  AND 企業CD=" & xTmpDelete(1,0)
			xSql = xSql & "  AND メーカーコード='" & xTmpDelete(2,0) & "'"
			xSql = xSql & "  AND メーカープライベートコード='" & xTmpDelete(3,0) & "'"
			xSql = xSql & "  AND 共通商品コード='" & xTmpDelete(4,0) & "'"
			xSql = xSql & "  AND 作成日時='" & xTmpDelete(5,0) & "'"
			call xDebugLog("crwcommon.asp","afInsUpdWorkTtoMasterT",3,Request("wkMakerCd"),Request("wkMakerPrvCd"),Request("wkCmGoodsCd"),xSql) '★★★デバッグログ
			objConn.execute xSql
			Response.Write err.description
			if err<>0 then
				objConn.RollbackTrans
				call csOutputLogTxt(err.number, "afInsUpdWorkTtoMasterT(crwcommon.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf020")
				exit function
			end if
		end if
		'いったんDelete
		xSql = ""
		if agblTblFlg=1 then
			xSql = "DELETE FROM M_FDB商品情報_価格他_企業 "
			xSql = xSql & "WHERE 企業CD=" & agstrGyosyaCd
		else
			xSql = "DELETE FROM M_FDB商品情報_価格他 "
			xSql = xSql & "WHERE 業者CD=" & agstrGyosyaCd
		end if
		xSql = xSql & " AND メーカーコード='" & Request("wkMakerCd") & "'"
		xSql = xSql & " AND メーカープライベートコード='" & Request("wkMakerPrvCd") & "'"
		xSql = xSql & " AND 共通商品コード='" & Request("wkCmGoodsCd") & "'"
		call xDebugLog("crwcommon.asp","afInsUpdWorkTtoMasterT",3,Request("wkMakerCd"),Request("wkMakerPrvCd"),Request("wkCmGoodsCd"),xSql) '★★★デバッグログ
		objConn.execute xSql
		if err<>0 then
			objConn.RollbackTrans
			call csOutputLogTxt(err.number, "afInsUpdWorkTtoMasterT(crwcommon.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf020")
			call xDebugLog("crwcommon.asp","afInsUpdWorkTtoMasterT",2,Request("wkMakerCd"),Request("wkMakerPrvCd"),Request("wkCmGoodsCd"),xSql) '★★★デバッグログ
			exit function
		end if
		if agblTblFlg=1 then
			xSql = "INSERT INTO M_FDB商品情報_価格他_企業 "
		else
			xSql = "INSERT INTO M_FDB商品情報_価格他 "
		end if
		xSql = xSql & "SELECT "
		xSql = xSql & "業者CD, メーカーコード, メーカープライベートコード, 共通商品コード, ユニット容量, ユニット単位コード, 消費税区分, "
		xSql = xSql & "消費税率, [tax agency code], メーカー希望小売価格区分, メーカー希望小売価格本体総額区分, メーカー希望小売価格, 新価格," 
		xSql = xSql & "希望小売価格切替日付, 新価格適用日, 空容器保証金単価, 空容器保証金単価切替日, 仕切価格, 二次卸価格, 三次卸価格, "
		xSql = xSql & "倉入れ条件, 二次直送条件, 三次直送条件, 小売直送条件, 条件単位, [納価・条件情報の更新日], 酒類識別区分, 酒類分類, 単品容量," 
		xSql = xSql & "アルコール分, ワインカラー, ワイン原産地, ワイン分類, エキス分, 製法品質表示コード, 製法品質内訳コード, 日本酒度, 酸度, "
		xSql = xSql & "都道府県コード, 酒類味分類, 清酒麹米名, 清酒麹米歩合, 清酒掛米名, 清酒掛米歩合, 清酒濃淡度区分, 洋酒分類, 調理方法有無区分," 
		xSql = xSql & "揚げる, 電子レンジ, フライパン, コンベクションオーブン, 湯煎, 蒸す, 煮る, オーブントースター, 自然解凍, 流水解凍, "
		xSql = xSql & "冷蔵庫解凍, 希釈, ﾕｰｻﾞID, 更新日付 "
		xSql = xSql & "FROM WM_FDB商品情報_価格他 WHERE SESSIONID = '" & Session.SessionID & "' "
		xSql = xSql & "AND 作成日時 = '" & agstrWkTime & "'"
		call xDebugLog("crwcommon.asp","afInsUpdWorkTtoMasterT",3,"","","",xSql) '★★★デバッグログ
		objConn.execute xSql
		if err<>0 then
			objConn.RollbackTrans
			call csOutputLogTxt(err.number, "afInsUpdWorkTtoMasterT(crwcommon.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf020")
			call xDebugLog("crwcommon.asp","afInsUpdWorkTtoMasterT",2,"","","",xSql) '★★★デバッグログ
			exit function
		end if
		'L_ﾛｸﾞに登録
		call csInsLog(0,xSql,1,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
	end select
	'⑤計算用栄養成分
	xSql = "SELECT * FROM WM_FDB商品情報_計算用栄養成分 "
	xSql = xSql & "WHERE SESSIONID = '" & Session.SessionID & "' "
	xSql = xSql & "AND 作成日時 = '" & agstrWkTime & "'"
	xResult = cfMkArraySearchData(xSql,xTemp,xData,false)
	select case xResult
	case SQL_NG			'異常終了
		objConn.RollbackTrans
		call csOutputLogTxt(err.number, "afInsUpdWorkTtoMasterT(crwcommon.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf020")
		exit function	
	case SQL_DATA_NONE	'データ無し
	case SQL_SUCCESS	'データ有り
		'TMP Delete
		if xTmpDeleteCount > 0 then
			xSql = "DELETE FROM TMP_FDB商品情報_計算用栄養成分 "
			xSql = xSql & "WHERE 業者CD=" & xTmpDelete(0,0)
			xSql = xSql & "  AND 企業CD=" & xTmpDelete(1,0)
			xSql = xSql & "  AND メーカーコード='" & xTmpDelete(2,0) & "'"
			xSql = xSql & "  AND メーカープライベートコード='" & xTmpDelete(3,0) & "'"
			xSql = xSql & "  AND 共通商品コード='" & xTmpDelete(4,0) & "'"
			xSql = xSql & "  AND 作成日時='" & xTmpDelete(5,0) & "'"
			call xDebugLog("crwcommon.asp","afInsUpdWorkTtoMasterT",3,Request("wkMakerCd"),Request("wkMakerPrvCd"),Request("wkCmGoodsCd"),xSql) '★★★デバッグログ
			objConn.execute xSql
			Response.Write err.description
			if err<>0 then
				objConn.RollbackTrans
				call csOutputLogTxt(err.number, "afInsUpdWorkTtoMasterT(crwcommon.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf020")
				call xDebugLog("crwcommon.asp","afInsUpdWorkTtoMasterT",2,Request("wkMakerCd"),Request("wkMakerPrvCd"),Request("wkCmGoodsCd"),xSql) '★★★デバッグログ
				exit function
			end if
		end if
		'いったんDelete
		xSql = ""
		if agblTblFlg=1 then
			xSql = "DELETE FROM M_FDB商品情報_計算用栄養成分_企業 "
			xSql = xSql & "WHERE 企業CD=" & agstrGyosyaCd
		else
			xSql = "DELETE FROM M_FDB商品情報_計算用栄養成分 "
			xSql = xSql & "WHERE 業者CD=" & agstrGyosyaCd
		end if
		xSql = xSql & " AND メーカーコード='" & Request("wkMakerCd") & "'"
		xSql = xSql & " AND メーカープライベートコード='" & Request("wkMakerPrvCd") & "'"
		xSql = xSql & " AND 共通商品コード='" & Request("wkCmGoodsCd") & "'"
		call xDebugLog("crwcommon.asp","afInsUpdWorkTtoMasterT",3,Request("wkMakerCd"),Request("wkMakerPrvCd"),Request("wkCmGoodsCd"),xSql) '★★★デバッグログ
		objConn.execute xSql
		if err<>0 then
			objConn.RollbackTrans
			call csOutputLogTxt(err.number, "afInsUpdWorkTtoMasterT(crwcommon.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf020")
			call xDebugLog("crwcommon.asp","afInsUpdWorkTtoMasterT",2,Request("wkMakerCd"),Request("wkMakerPrvCd"),Request("wkCmGoodsCd"),xSql) '★★★デバッグログ
			exit function
		end if
		if agblTblFlg=1 then
			xSql = "INSERT INTO M_FDB商品情報_計算用栄養成分_企業 "
		else
			xSql = "INSERT INTO M_FDB商品情報_計算用栄養成分 "
		end if
		xSql = xSql & "SELECT "
		xSql = xSql & "業者CD, メーカーコード, メーカープライベートコード, 共通商品コード, [計算用栄養成分：分析・計算単位], "
		xSql = xSql & "[計算用栄養成分：分析・計算区分（栄養表示基準５項目）], [計算用栄養成分：エネルギー（ｋｃａｌ）], "
		xSql = xSql & "[計算用栄養成分：たんぱく質（ｇ）], [計算用栄養成分：脂質（ｇ）], [計算用栄養成分：炭水化物（ｇ）]," 
		xSql = xSql & "[計算用栄養成分：ナトリウム（ｍｇ）], [計算用栄養成分：分析・計算区分（栄養表示基準５項目以外）], "
		xSql = xSql & "[計算用栄養成分：灰分（ｇ）], [計算用栄養成分：カリウム（ｍｇ）], [計算用栄養成分：カルシウム（ｍｇ）]," 
		xSql = xSql & "[計算用栄養成分：マグネシウム（ｍｇ）], [計算用栄養成分：リン（ｍｇ）], [計算用栄養成分：鉄（ｍｇ）], "
		xSql = xSql & "[計算用栄養成分：亜鉛（ｍｇ）], [計算用栄養成分：銅（ｍｇ）], [計算用栄養成分：マンガン（ｍｇ）], "
		xSql = xSql & "[計算用栄養成分：ビタミンＡ（μｇ）], [計算用栄養成分：レチノール（μｇ）], [計算用栄養成分：α－カロテン（μｇ）], "
		xSql = xSql & "[計算用栄養成分：β－カロテン（μｇ）], [計算用栄養成分：クリプトキサンチン（μｇ）], "
		xSql = xSql & "[計算用栄養成分：β－カロテン当量（μｇ）], [計算用栄養成分：レチノール当量（μｇ）], "
		xSql = xSql & "[計算用栄養成分：ビタミンＤ（μｇ）], [計算用栄養成分：ビタミンＥ（ｍｇ）], [計算用栄養成分：α－トコフェロール（ｍｇ）], "
		xSql = xSql & "[計算用栄養成分：β－トコフェロール（ｍｇ）], [計算用栄養成分：γ－トコフェロール（ｍｇ）], "
		xSql = xSql & "[計算用栄養成分：δ－トコフェロール（ｍｇ）], [計算用栄養成分：ビタミンＫ（μｇ）], "
		xSql = xSql & "[計算用栄養成分：ビタミンＢ１（ｍｇ）], [計算用栄養成分：ビタミンＢ２（ｍｇ）], [計算用栄養成分：ナイアシン（ｍｇ）], "
		xSql = xSql & "[計算用栄養成分：ビタミンＢ６（ｍｇ）], [計算用栄養成分：ビタミンＢ１２（μｇ）], [計算用栄養成分：葉酸（μｇ）], "
		xSql = xSql & "[計算用栄養成分：パントテン酸（ｍｇ）], [計算用栄養成分：ビタミンＣ（ｍｇ）], [計算用栄養成分：飽和脂肪酸（ｇ）], "
		xSql = xSql & "[計算用栄養成分：一価不飽和脂肪酸（ｇ）], [計算用栄養成分：多価不飽和脂肪酸（ｇ）], "
		xSql = xSql & "[計算用栄養成分：コレステロール（ｍｇ）], [計算用栄養成分：水溶性食物繊維（ｇ）], "
		xSql = xSql & "[計算用栄養成分：不水溶性食物繊維（ｇ）], [計算用栄養成分：食物繊維総量（ｇ）], [計算用栄養成分：糖質（ｇ）], "
		xSql = xSql & "[計算用栄養成分：食塩相当量（ｇ）], [計算用栄養成分：ショ糖（ｇ）], [計算用栄養成分：クロム（μｇ）], "
		xSql = xSql & "[計算用栄養成分：セレン（μｇ）], [計算用栄養成分：ヨウ素（μｇ）], [計算用栄養成分：ビオチン（μｇ）]," 
		xSql = xSql & "[計算用栄養成分：糖類（ｇ）], ﾕｰｻﾞID, 更新日付 "
		xSql = xSql & "FROM WM_FDB商品情報_計算用栄養成分 WHERE SESSIONID = '" & Session.SessionID & "' "
		xSql = xSql & "AND 作成日時 = '" & agstrWkTime & "'"
		call xDebugLog("crwcommon.asp","afInsUpdWorkTtoMasterT",3,"","","",xSql) '★★★デバッグログ
		objConn.execute xSql
		if err<>0 then
			objConn.RollbackTrans
			call csOutputLogTxt(err.number, "afInsUpdWorkTtoMasterT(crwcommon.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf020")
			call xDebugLog("crwcommon.asp","afInsUpdWorkTtoMasterT",2,"","","",xSql) '★★★デバッグログ
			exit function
		end if
		'L_ﾛｸﾞに登録
		call csInsLog(0,xSql,1,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
	end select
	'⑥表示1
	xSql = "SELECT * FROM WM_FDB商品情報_表示1 "
	xSql = xSql & "WHERE SESSIONID = '" & Session.SessionID & "' "
	xSql = xSql & "AND 作成日時 = '" & agstrWkTime & "'"
	xResult = cfMkArraySearchData(xSql,xTemp,xData,false)
	select case xResult
	case SQL_NG			'異常終了
		objConn.RollbackTrans
		call csOutputLogTxt(err.number, "afInsUpdWorkTtoMasterT(crwcommon.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf020")
		exit function	
	case SQL_DATA_NONE	'データ無し
	case SQL_SUCCESS	'データ有り
		'TMP Delete
		if xTmpDeleteCount > 0 then
			xSql = "DELETE FROM TMP_FDB商品情報_表示1 "
			xSql = xSql & "WHERE 業者CD=" & xTmpDelete(0,0)
			xSql = xSql & "  AND 企業CD=" & xTmpDelete(1,0)
			xSql = xSql & "  AND メーカーコード='" & xTmpDelete(2,0) & "'"
			xSql = xSql & "  AND メーカープライベートコード='" & xTmpDelete(3,0) & "'"
			xSql = xSql & "  AND 共通商品コード='" & xTmpDelete(4,0) & "'"
			xSql = xSql & "  AND 作成日時='" & xTmpDelete(5,0) & "'"
			call xDebugLog("crwcommon.asp","afInsUpdWorkTtoMasterT",3,Request("wkMakerCd"),Request("wkMakerPrvCd"),Request("wkCmGoodsCd"),xSql) '★★★デバッグログ
			objConn.execute xSql
			Response.Write err.description
			if err<>0 then
				objConn.RollbackTrans
				call csOutputLogTxt(err.number, "afInsUpdWorkTtoMasterT(crwcommon.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf020")
				call xDebugLog("crwcommon.asp","afInsUpdWorkTtoMasterT",2,Request("wkMakerCd"),Request("wkMakerPrvCd"),Request("wkCmGoodsCd"),xSql) '★★★デバッグログ
				exit function
			end if
		end if
		'いったんDelete
		xSql = ""
		if agblTblFlg=1 then
			xSql = "DELETE FROM M_FDB商品情報_表示1_企業 "
			xSql = xSql & "WHERE 企業CD=" & agstrGyosyaCd
		else
			xSql = "DELETE FROM M_FDB商品情報_表示1 "
			xSql = xSql & "WHERE 業者CD=" & agstrGyosyaCd
		end if	
		xSql = xSql & " AND メーカーコード='" & Request("wkMakerCd") & "'"
		xSql = xSql & " AND メーカープライベートコード='" & Request("wkMakerPrvCd") & "'"
		xSql = xSql & " AND 共通商品コード='" & Request("wkCmGoodsCd") & "'"
		call xDebugLog("crwcommon.asp","afInsUpdWorkTtoMasterT",3,Request("wkMakerCd"),Request("wkMakerPrvCd"),Request("wkCmGoodsCd"),xSql) '★★★デバッグログ
		objConn.execute xSql
		if err<>0 then
			objConn.RollbackTrans
			call csOutputLogTxt(err.number, "afInsUpdWorkTtoMasterT(crwcommon.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf020")
			call xDebugLog("crwcommon.asp","afInsUpdWorkTtoMasterT",2,Request("wkMakerCd"),Request("wkMakerPrvCd"),Request("wkCmGoodsCd"),xSql) '★★★デバッグログ
			exit function
		end if
		if agblTblFlg=1 then
			xSql = "INSERT INTO M_FDB商品情報_表示1_企業 "
		else
			xSql = "INSERT INTO M_FDB商品情報_表示1 "
		end if
		xSql = xSql & "SELECT "
		xSql = xSql & "業者CD, メーカーコード, メーカープライベートコード, 共通商品コード, 容器材質表示の有無, 使用資材, [使用資材（部位名）], "
        xSql = xSql & "製造年月日の表示有無, [賞味期限・消費期限の表示有無], 原産国コード, 原産国, 一括表示の有無, [一括表示：名称区分], "
        xSql = xSql & "[一括表示：名称], [一括表示：原材料名], [一括表示：内容量], [内容量表示（カナ）], [一括表示：固形量], [一括表示：内容総量]," 
        xSql = xSql & "[一括表示：保存方法], [一括表示：原料原産地名], ﾕｰｻﾞID, 更新日付 "
		xSql = xSql & "FROM WM_FDB商品情報_表示1 WHERE SESSIONID = '" & Session.SessionID & "' "
		xSql = xSql & "AND 作成日時 = '" & agstrWkTime & "'"
		call xDebugLog("crwcommon.asp","afInsUpdWorkTtoMasterT",3,"","","",xSql) '★★★デバッグログ
		objConn.execute xSql
		if err<>0 then
			objConn.RollbackTrans
			call csOutputLogTxt(err.number, "afInsUpdWorkTtoMasterT(crwcommon.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf020")
			call xDebugLog("crwcommon.asp","afInsUpdWorkTtoMasterT",2,"","","",xSql) '★★★デバッグログ
			exit function
		end if
		'L_ﾛｸﾞに登録
		call csInsLog(0,xSql,1,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
	end select
	'⑦表示2
	xSql = "SELECT * FROM WM_FDB商品情報_表示2 "
	xSql = xSql & "WHERE SESSIONID = '" & Session.SessionID & "' "
	xSql = xSql & "AND 作成日時 = '" & agstrWkTime & "'"
	xResult = cfMkArraySearchData(xSql,xTemp,xData,false)
	select case xResult
	case SQL_NG			'異常終了
		objConn.RollbackTrans
		call csOutputLogTxt(err.number, "afInsUpdWorkTtoMasterT(crwcommon.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf020")
		exit function	
	case SQL_DATA_NONE	'データ無し
	case SQL_SUCCESS	'データ有り
		'TMP Delete
		if xTmpDeleteCount > 0 then
			xSql = "DELETE FROM TMP_FDB商品情報_表示2 "
			xSql = xSql & "WHERE 業者CD=" & xTmpDelete(0,0)
			xSql = xSql & "  AND 企業CD=" & xTmpDelete(1,0)
			xSql = xSql & "  AND メーカーコード='" & xTmpDelete(2,0) & "'"
			xSql = xSql & "  AND メーカープライベートコード='" & xTmpDelete(3,0) & "'"
			xSql = xSql & "  AND 共通商品コード='" & xTmpDelete(4,0) & "'"
			xSql = xSql & "  AND 作成日時='" & xTmpDelete(5,0) & "'"
			call xDebugLog("crwcommon.asp","afInsUpdWorkTtoMasterT",3,Request("wkMakerCd"),Request("wkMakerPrvCd"),Request("wkCmGoodsCd"),xSql) '★★★デバッグログ
			objConn.execute xSql
			Response.Write err.description
			if err<>0 then
				objConn.RollbackTrans
				call csOutputLogTxt(err.number, "afInsUpdWorkTtoMasterT(crwcommon.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf020")
				call xDebugLog("crwcommon.asp","afInsUpdWorkTtoMasterT",2,Request("wkMakerCd"),Request("wkMakerPrvCd"),Request("wkCmGoodsCd"),xSql) '★★★デバッグログ
				exit function
			end if
		end if
		'いったんDelete
		xSql = ""
		if agblTblFlg=1 then
			xSql = "DELETE FROM M_FDB商品情報_表示2_企業 "
			xSql = xSql & "WHERE 企業CD=" & agstrGyosyaCd
		else
			xSql = "DELETE FROM M_FDB商品情報_表示2 "
			xSql = xSql & "WHERE 業者CD=" & agstrGyosyaCd
		end if
		xSql = xSql & " AND メーカーコード='" & Request("wkMakerCd") & "'"
		xSql = xSql & " AND メーカープライベートコード='" & Request("wkMakerPrvCd") & "'"
		xSql = xSql & " AND 共通商品コード='" & Request("wkCmGoodsCd") & "'"
		call xDebugLog("crwcommon.asp","afInsUpdWorkTtoMasterT",3,Request("wkMakerCd"),Request("wkMakerPrvCd"),Request("wkCmGoodsCd"),xSql) '★★★デバッグログ
		objConn.execute xSql
		if err<>0 then
			objConn.RollbackTrans
			call csOutputLogTxt(err.number, "afInsUpdWorkTtoMasterT(crwcommon.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf020")
			call xDebugLog("crwcommon.asp","afInsUpdWorkTtoMasterT",2,Request("wkMakerCd"),Request("wkMakerPrvCd"),Request("wkCmGoodsCd"),xSql) '★★★デバッグログ
			exit function
		end if
		if agblTblFlg=1 then
			xSql = "INSERT INTO M_FDB商品情報_表示2_企業 "
		else
			xSql = "INSERT INTO M_FDB商品情報_表示2 "
		end if
		xSql = xSql & "SELECT "
		xSql = xSql & "業者CD, メーカーコード, メーカープライベートコード, 共通商品コード, [一括表示：使用上の注意], [一括表示：使用方法], "
        xSql = xSql & "[一括表示：殺菌方法], [一括表示：凍結前加熱の有無], [一括表示：加熱調理の必要性], [一括表示：でん粉含有量], "
        xSql = xSql & "[一括表示：無脂乳固形分], [一括表示：乳脂肪分], [一括表示：期限], [一括表示：その他表示], 産地表示対象原材料の有無," 
        xSql = xSql & "産地表示対象原材料の名称, 産地表示対象原材料の産地, 対象原材料に占める表示産地原材料の割合, ﾕｰｻﾞID, 更新日付 "
		xSql = xSql & "FROM WM_FDB商品情報_表示2 WHERE SESSIONID = '" & Session.SessionID & "' "
		xSql = xSql & "AND 作成日時 = '" & agstrWkTime & "'"
		call xDebugLog("crwcommon.asp","afInsUpdWorkTtoMasterT",3,"","","",xSql) '★★★デバッグログ
		objConn.execute xSql
		if err<>0 then
			objConn.RollbackTrans
			call csOutputLogTxt(err.number, "afInsUpdWorkTtoMasterT(crwcommon.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf020")
			call xDebugLog("crwcommon.asp","afInsUpdWorkTtoMasterT",2,"","","",xSql) '★★★デバッグログ
			exit function
		end if
		'L_ﾛｸﾞに登録
		call csInsLog(0,xSql,1,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
	end select
	'⑧表示用栄養成分
	xSql = "SELECT * FROM WM_FDB商品情報_表示用栄養成分 "
	xSql = xSql & "WHERE SESSIONID = '" & Session.SessionID & "' "
	xSql = xSql & "AND 作成日時 = '" & agstrWkTime & "'"
	xResult = cfMkArraySearchData(xSql,xTemp,xData,false)
	select case xResult
	case SQL_NG			'異常終了
		objConn.RollbackTrans
		call csOutputLogTxt(err.number, "afInsUpdWorkTtoMasterT(crwcommon.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf020")
		exit function	
	case SQL_DATA_NONE	'データ無し
	case SQL_SUCCESS	'データ有り
		'TMP Delete
		if xTmpDeleteCount > 0 then
			xSql = "DELETE FROM TMP_FDB商品情報_表示用栄養成分 "
			xSql = xSql & "WHERE 業者CD=" & xTmpDelete(0,0)
			xSql = xSql & "  AND 企業CD=" & xTmpDelete(1,0)
			xSql = xSql & "  AND メーカーコード='" & xTmpDelete(2,0) & "'"
			xSql = xSql & "  AND メーカープライベートコード='" & xTmpDelete(3,0) & "'"
			xSql = xSql & "  AND 共通商品コード='" & xTmpDelete(4,0) & "'"
			xSql = xSql & "  AND 作成日時='" & xTmpDelete(5,0) & "'"
			call xDebugLog("crwcommon.asp","afInsUpdWorkTtoMasterT",3,Request("wkMakerCd"),Request("wkMakerPrvCd"),Request("wkCmGoodsCd"),xSql) '★★★デバッグログ
			objConn.execute xSql
			Response.Write err.description
			if err<>0 then
				objConn.RollbackTrans
				call csOutputLogTxt(err.number, "afInsUpdWorkTtoMasterT(crwcommon.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf020")
				call xDebugLog("crwcommon.asp","afInsUpdWorkTtoMasterT",2,Request("wkMakerCd"),Request("wkMakerPrvCd"),Request("wkCmGoodsCd"),xSql) '★★★デバッグログ
				exit function
			end if
		end if
		'いったんDelete
		xSql = ""
		if agblTblFlg=1 then
			xSql = "DELETE FROM M_FDB商品情報_表示用栄養成分_企業 "
			xSql = xSql & "WHERE 企業CD=" & agstrGyosyaCd
		else
			xSql = "DELETE FROM M_FDB商品情報_表示用栄養成分 "
			xSql = xSql & "WHERE 業者CD=" & agstrGyosyaCd
		end if
		xSql = xSql & " AND メーカーコード='" & Request("wkMakerCd") & "'"
		xSql = xSql & " AND メーカープライベートコード='" & Request("wkMakerPrvCd") & "'"
		xSql = xSql & " AND 共通商品コード='" & Request("wkCmGoodsCd") & "'"
		call xDebugLog("crwcommon.asp","afInsUpdWorkTtoMasterT",3,Request("wkMakerCd"),Request("wkMakerPrvCd"),Request("wkCmGoodsCd"),xSql) '★★★デバッグログ
		objConn.execute xSql
		if err<>0 then
			objConn.RollbackTrans
			call csOutputLogTxt(err.number, "afInsUpdWorkTtoMasterT(crwcommon.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf020")
			call xDebugLog("crwcommon.asp","afInsUpdWorkTtoMasterT",2,Request("wkMakerCd"),Request("wkMakerPrvCd"),Request("wkCmGoodsCd"),xSql) '★★★デバッグログ
			exit function
		end if
		if agblTblFlg=1 then
			xSql = "INSERT INTO M_FDB商品情報_表示用栄養成分_企業 "
		else
			xSql = "INSERT INTO M_FDB商品情報_表示用栄養成分 "
		end if
		xSql = xSql & "SELECT "
		xSql = xSql & "業者CD, メーカーコード, メーカープライベートコード, 共通商品コード, 栄養成分表示の有無, 栄養成分強調表示, "
        xSql = xSql & "[表示栄養成分：分析・計算単位], [表示栄養成分：分析・計算区分], [表示栄養成分：エネルギー], [表示栄養成分：たんぱく質]," 
        xSql = xSql & "[表示栄養成分：脂質], [表示栄養成分：炭水化物], [表示栄養成分：ナトリウム], [表示栄養成分：灰分], [表示栄養成分：カリウム]," 
        xSql = xSql & "[表示栄養成分：カルシウム], [表示栄養成分：マグネシウム], [表示栄養成分：リン], [表示栄養成分：鉄], [表示栄養成分：亜鉛], "
        xSql = xSql & "[表示栄養成分：銅], [表示栄養成分：マンガン], [表示栄養成分：ビタミンＡ], [表示栄養成分：レチノール], "
        xSql = xSql & "[表示栄養成分：α－カロテン], [表示栄養成分：β－カロテン], [表示栄養成分：クリプトキサンチン], "
        xSql = xSql & "[表示栄養成分：β－カロテン当量], [表示栄養成分：レチノール当量], [表示栄養成分：ビタミンＤ], [表示栄養成分：ビタミンＥ], "
        xSql = xSql & "[表示栄養成分：α－トコフェロール], [表示栄養成分：β－トコフェロール], [表示栄養成分：γ－トコフェロール], "
        xSql = xSql & "[表示栄養成分：δ－トコフェロール], [表示栄養成分：ビタミンＫ], [表示栄養成分：ビタミンＢ１], [表示栄養成分：ビタミンＢ２], "
        xSql = xSql & "[表示栄養成分：ナイアシン], [表示栄養成分：ビタミンＢ６], [表示栄養成分：ビタミンＢ１２], [表示栄養成分：葉酸], "
        xSql = xSql & "[表示栄養成分：パントテン酸], [表示栄養成分：ビタミンＣ], [表示栄養成分：飽和脂肪酸], [表示栄養成分：一価不飽和脂肪酸]," 
        xSql = xSql & "[表示栄養成分：多価不飽和脂肪酸], [表示栄養成分：コレステロール], [表示栄養成分：水溶性食物繊維], "
        xSql = xSql & "[表示栄養成分：不溶性食物繊維], [表示栄養成分：食物繊維総量], [表示栄養成分：糖質], [表示栄養成分：食塩相当量], "
        xSql = xSql & "[表示栄養成分：ショ糖], [表示栄養成分：クロム], [表示栄養成分：セレン], [表示栄養成分：ヨウ素], [表示栄養成分：ビオチン], "
        xSql = xSql & "[表示栄養成分：糖類], ﾕｰｻﾞID, 更新日付 "
		xSql = xSql & "FROM WM_FDB商品情報_表示用栄養成分 WHERE SESSIONID = '" & Session.SessionID & "' "
		xSql = xSql & "AND 作成日時 = '" & agstrWkTime & "'"
		call xDebugLog("crwcommon.asp","afInsUpdWorkTtoMasterT",3,"","","",xSql) '★★★デバッグログ
		objConn.execute xSql
		if err<>0 then
			objConn.RollbackTrans
			call csOutputLogTxt(err.number, "afInsUpdWorkTtoMasterT(crwcommon.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf020")
			call xDebugLog("crwcommon.asp","afInsUpdWorkTtoMasterT",2,"","","",xSql) '★★★デバッグログ
			exit function
		end if
		'L_ﾛｸﾞに登録
		call csInsLog(0,xSql,1,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
	end select
	'⑨品質一般
	xSql = "SELECT * FROM WM_FDB商品情報_品質一般 "
	xSql = xSql & "WHERE SESSIONID = '" & Session.SessionID & "' "
	xSql = xSql & "AND 作成日時 = '" & agstrWkTime & "'"
	xResult = cfMkArraySearchData(xSql,xTemp,xData,false)
	select case xResult
	case SQL_NG			'異常終了
		objConn.RollbackTrans
		call csOutputLogTxt(err.number, "afInsUpdWorkTtoMasterT(crwcommon.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf020")
		exit function	
	case SQL_DATA_NONE	'データ無し
	case SQL_SUCCESS	'データ有り
		'TMP Delete
		if xTmpDeleteCount > 0 then
			xSql = "DELETE FROM TMP_FDB商品情報_品質一般 "
			xSql = xSql & "WHERE 業者CD=" & xTmpDelete(0,0)
			xSql = xSql & "  AND 企業CD=" & xTmpDelete(1,0)
			xSql = xSql & "  AND メーカーコード='" & xTmpDelete(2,0) & "'"
			xSql = xSql & "  AND メーカープライベートコード='" & xTmpDelete(3,0) & "'"
			xSql = xSql & "  AND 共通商品コード='" & xTmpDelete(4,0) & "'"
			xSql = xSql & "  AND 作成日時='" & xTmpDelete(5,0) & "'"
			call xDebugLog("crwcommon.asp","afInsUpdWorkTtoMasterT",3,Request("wkMakerCd"),Request("wkMakerPrvCd"),Request("wkCmGoodsCd"),xSql) '★★★デバッグログ
			objConn.execute xSql
			Response.Write err.description
			if err<>0 then
				objConn.RollbackTrans
				call csOutputLogTxt(err.number, "afInsUpdWorkTtoMasterT(crwcommon.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf020")
				call xDebugLog("crwcommon.asp","afInsUpdWorkTtoMasterT",2,Request("wkMakerCd"),Request("wkMakerPrvCd"),Request("wkCmGoodsCd"),xSql) '★★★デバッグログ
				exit function
			end if
		end if
		'いったんDelete
		xSql = ""
		if agblTblFlg=1 then
			xSql = "DELETE FROM M_FDB商品情報_品質一般_企業 "
			xSql = xSql & "WHERE 企業CD=" & agstrGyosyaCd
		else
			xSql = "DELETE FROM M_FDB商品情報_品質一般 "
			xSql = xSql & "WHERE 業者CD=" & agstrGyosyaCd
		end if
		xSql = xSql & " AND メーカーコード='" & Request("wkMakerCd") & "'"
		xSql = xSql & " AND メーカープライベートコード='" & Request("wkMakerPrvCd") & "'"
		xSql = xSql & " AND 共通商品コード='" & Request("wkCmGoodsCd") & "'"
		call xDebugLog("crwcommon.asp","afInsUpdWorkTtoMasterT",3,Request("wkMakerCd"),Request("wkMakerPrvCd"),Request("wkCmGoodsCd"),xSql) '★★★デバッグログ
		objConn.execute xSql
		if err<>0 then
			objConn.RollbackTrans
			call csOutputLogTxt(err.number, "afInsUpdWorkTtoMasterT(crwcommon.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf020")
			call xDebugLog("crwcommon.asp","afInsUpdWorkTtoMasterT",2,Request("wkMakerCd"),Request("wkMakerPrvCd"),Request("wkCmGoodsCd"),xSql) '★★★デバッグログ
			exit function
		end if
		if agblTblFlg=1 then
			xSql = "INSERT INTO M_FDB商品情報_品質一般_企業 "
		else
			xSql = "INSERT INTO M_FDB商品情報_品質一般 "
		end if
		xSql = xSql & "SELECT "
		xSql = xSql & "業者CD, メーカーコード, メーカープライベートコード, 共通商品コード, 業界カテゴリ分類, 原型バラ単位の重量規定, "
        xSql = xSql & "原型バラ重量, [原型バラサイズ＜幅＞], [原型バラサイズ＜高さ＞], [原型バラサイズ＜奥行＞], 原型バラの単品当たり入数目安, "
        xSql = xSql & "[召し上がり方・利用方法], 製造者名, 製造者住所, 製造者電話番号, 販売者名, 販売者住所, 販売者電話番号, 輸入者名, 輸入者住所," 
        xSql = xSql & "輸入者電話番号, 加工者名, 加工者住所, 消費者問い合わせ先, 品質情報作成承認日, 品質保持剤の有無, [有機・特定栽培表示], "
        xSql = xSql & "[警告・ＰＬ対応表示], 病者用食品, [妊産婦、授乳婦用調製粉乳], 乳幼児用調製粉乳, [えん下困難者用食品（高齢者用食品）], 特定保健用食品, 栄養機能食品, "
'2014/05/08 Upd Start
'       xSql = xSql & "特別用途食品等の商品コメント, ﾕｰｻﾞID, 更新日付 "
        xSql = xSql & "特別用途食品等の商品コメント, 米トレーサビリティ対象区分, ﾕｰｻﾞID, 更新日付 "
'2014/05/08 Upd End
		xSql = xSql & "FROM WM_FDB商品情報_品質一般 WHERE SESSIONID = '" & Session.SessionID & "' "
		xSql = xSql & "AND 作成日時 = '" & agstrWkTime & "'"
		call xDebugLog("crwcommon.asp","afInsUpdWorkTtoMasterT",3,"","","",xSql) '★★★デバッグログ
		objConn.execute xSql
		if err<>0 then
			objConn.RollbackTrans
			call csOutputLogTxt(err.number, "afInsUpdWorkTtoMasterT(crwcommon.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf020")
			call xDebugLog("crwcommon.asp","afInsUpdWorkTtoMasterT",2,"","","",xSql) '★★★デバッグログ
			exit function
		end if
		'L_ﾛｸﾞに登録
		call csInsLog(0,xSql,1,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
	end select
	'⑩品質詳細
	xSql = "SELECT * FROM WM_FDB商品情報_品質詳細 "
	xSql = xSql & "WHERE SESSIONID = '" & Session.SessionID & "' "
	xSql = xSql & "AND 作成日時 = '" & agstrWkTime & "'"
	xResult = cfMkArraySearchData(xSql,xTemp,xData,false)
	select case xResult
	case SQL_NG			'異常終了
		objConn.RollbackTrans
		call csOutputLogTxt(err.number, "afInsUpdWorkTtoMasterT(crwcommon.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf020")
		exit function	
	case SQL_DATA_NONE	'データ無し
	case SQL_SUCCESS	'データ有り
		'TMP Delete
		if xTmpDeleteCount > 0 then
			xSql = "DELETE FROM TMP_FDB商品情報_品質詳細 "
			xSql = xSql & "WHERE 業者CD=" & xTmpDelete(0,0)
			xSql = xSql & "  AND 企業CD=" & xTmpDelete(1,0)
			xSql = xSql & "  AND メーカーコード='" & xTmpDelete(2,0) & "'"
			xSql = xSql & "  AND メーカープライベートコード='" & xTmpDelete(3,0) & "'"
			xSql = xSql & "  AND 共通商品コード='" & xTmpDelete(4,0) & "'"
			xSql = xSql & "  AND 作成日時='" & xTmpDelete(5,0) & "'"
			call xDebugLog("crwcommon.asp","afInsUpdWorkTtoMasterT",3,Request("wkMakerCd"),Request("wkMakerPrvCd"),Request("wkCmGoodsCd"),xSql) '★★★デバッグログ
			objConn.execute xSql
			Response.Write err.description
			if err<>0 then
				objConn.RollbackTrans
				call csOutputLogTxt(err.number, "afInsUpdWorkTtoMasterT(crwcommon.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf020")
				call xDebugLog("crwcommon.asp","afInsUpdWorkTtoMasterT",2,Request("wkMakerCd"),Request("wkMakerPrvCd"),Request("wkCmGoodsCd"),xSql) '★★★デバッグログ
				exit function
			end if
		end if
		'いったんDelete
		xSql = ""
		if agblTblFlg=1 then
			xSql = "DELETE FROM M_FDB商品情報_品質詳細_企業 "
			xSql = xSql & "WHERE 企業CD=" & agstrGyosyaCd
		else
			xSql = "DELETE FROM M_FDB商品情報_品質詳細 "
			xSql = xSql & "WHERE 業者CD=" & agstrGyosyaCd
		end if
		xSql = xSql & " AND メーカーコード='" & Request("wkMakerCd") & "'"
		xSql = xSql & " AND メーカープライベートコード='" & Request("wkMakerPrvCd") & "'"
		xSql = xSql & " AND 共通商品コード='" & Request("wkCmGoodsCd") & "'"
		call xDebugLog("crwcommon.asp","afInsUpdWorkTtoMasterT",3,Request("wkMakerCd"),Request("wkMakerPrvCd"),Request("wkCmGoodsCd"),xSql) '★★★デバッグログ
		objConn.execute xSql
		if err<>0 then
			objConn.RollbackTrans
			call csOutputLogTxt(err.number, "afInsUpdWorkTtoMasterT(crwcommon.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf020")
			call xDebugLog("crwcommon.asp","afInsUpdWorkTtoMasterT",2,Request("wkMakerCd"),Request("wkMakerPrvCd"),Request("wkCmGoodsCd"),xSql) '★★★デバッグログ
			exit function
		end if
		if agblTblFlg=1 then
			xSql = "INSERT INTO M_FDB商品情報_品質詳細_企業 "
		else
			xSql = "INSERT INTO M_FDB商品情報_品質詳細 "
		end if
		xSql = xSql & "SELECT 業者CD,メーカーコード,メーカープライベートコード,共通商品コード,"
		xSql = xSql & "[製造者のＰＬ保険加入内容],[製造工場のアレルゲンコンタミ注意喚起],[販売者のＰＬ保険加入内容],"
		xSql = xSql & "[品質系・栄養情報の更新日],[原材料（個別）],[原材料（個別）の配合比率],[製造工程図],[製造工程図_拡張子],"
		xSql = xSql & "[自社検査室の有無],[品質規格と管理基準],[品質規格と管理基準_拡張子],ﾕｰｻﾞID,更新日付 "
		xSql = xSql & "FROM WM_FDB商品情報_品質詳細 WHERE SESSIONID = '" & Session.SessionID & "' "
		xSql = xSql & "AND 作成日時 = '" & agstrWkTime & "'"
		call xDebugLog("crwcommon.asp","afInsUpdWorkTtoMasterT",3,"","","",xSql) '★★★デバッグログ
		objConn.execute xSql
		if err<>0 then
			objConn.RollbackTrans
			call csOutputLogTxt(err.number, "afInsUpdWorkTtoMasterT(crwcommon.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf020")
			call xDebugLog("crwcommon.asp","afInsUpdWorkTtoMasterT",2,"","","",xSql) '★★★デバッグログ
			exit function
		end if
		'L_ﾛｸﾞに登録
		call csInsLog(0,xSql,1,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
	end select
	'⑩品質詳細2
	xSql = "SELECT * FROM WM_FDB商品情報_品質詳細2 "
	xSql = xSql & "WHERE SESSIONID = '" & Session.SessionID & "' "
	xSql = xSql & "AND 作成日時 = '" & agstrWkTime & "'"
	xResult = cfMkArraySearchData(xSql,xTemp,xData,false)
	select case xResult
	case SQL_NG			'異常終了
		objConn.RollbackTrans
		call csOutputLogTxt(err.number, "afInsUpdWorkTtoMasterT(crwcommon.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf020")
		exit function	
	case SQL_DATA_NONE	'データ無し
	case SQL_SUCCESS	'データ有り
		'TMP Delete
		if xTmpDeleteCount > 0 then
			xSql = "DELETE FROM TMP_FDB商品情報_品質詳細2 "
			xSql = xSql & "WHERE 業者CD=" & xTmpDelete(0,0)
			xSql = xSql & "  AND 企業CD=" & xTmpDelete(1,0)
			xSql = xSql & "  AND メーカーコード='" & xTmpDelete(2,0) & "'"
			xSql = xSql & "  AND メーカープライベートコード='" & xTmpDelete(3,0) & "'"
			xSql = xSql & "  AND 共通商品コード='" & xTmpDelete(4,0) & "'"
			xSql = xSql & "  AND 作成日時='" & xTmpDelete(5,0) & "'"
			call xDebugLog("crwcommon.asp","afInsUpdWorkTtoMasterT",3,Request("wkMakerCd"),Request("wkMakerPrvCd"),Request("wkCmGoodsCd"),xSql) '★★★デバッグログ
			objConn.execute xSql
			Response.Write err.description
			if err<>0 then
				objConn.RollbackTrans
				call csOutputLogTxt(err.number, "afInsUpdWorkTtoMasterT(crwcommon.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf020")
				call xDebugLog("crwcommon.asp","afInsUpdWorkTtoMasterT",2,Request("wkMakerCd"),Request("wkMakerPrvCd"),Request("wkCmGoodsCd"),xSql) '★★★デバッグログ
				exit function
			end if
		end if
		'いったんDelete
		xSql = ""
		if agblTblFlg=1 then
			xSql = "DELETE FROM M_FDB商品情報_品質詳細2_企業 "
			xSql = xSql & "WHERE 企業CD=" & agstrGyosyaCd
		else
			xSql = "DELETE FROM M_FDB商品情報_品質詳細2 "
			xSql = xSql & "WHERE 業者CD=" & agstrGyosyaCd
		end if
		xSql = xSql & " AND メーカーコード='" & Request("wkMakerCd") & "'"
		xSql = xSql & " AND メーカープライベートコード='" & Request("wkMakerPrvCd") & "'"
		xSql = xSql & " AND 共通商品コード='" & Request("wkCmGoodsCd") & "'"
		call xDebugLog("crwcommon.asp","afInsUpdWorkTtoMasterT",3,Request("wkMakerCd"),Request("wkMakerPrvCd"),Request("wkCmGoodsCd"),xSql) '★★★デバッグログ
		objConn.execute xSql
		if err<>0 then
			objConn.RollbackTrans
			call csOutputLogTxt(err.number, "afInsUpdWorkTtoMasterT(crwcommon.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf020")
			call xDebugLog("crwcommon.asp","afInsUpdWorkTtoMasterT",2,Request("wkMakerCd"),Request("wkMakerPrvCd"),Request("wkCmGoodsCd"),xSql) '★★★デバッグログ
			exit function
		end if
		if agblTblFlg=1 then
			xSql = "INSERT INTO M_FDB商品情報_品質詳細2_企業 "
		else
			xSql = "INSERT INTO M_FDB商品情報_品質詳細2 "
		end if
		xSql = xSql & "SELECT 業者CD,メーカーコード,メーカープライベートコード,共通商品コード,"
		xSql = xSql & "[期限表示例],[販売者ＰＬ保険加入の有無],[製造者ＰＬ保険加入の有無],"
		xSql = xSql & "[工場名],[工場住所],[金属探知器の有無],[金属探知器（ＦＥ）],[金属探知器（ＳＵＳ）],"
		xSql = xSql & "[その他異物除去方法],[ウエイトチェッカーの有無],[アレルギー物質コンタミ可能性の有無],"
		xSql = xSql & "[品質規格（検査項目）],[品質規格（管理基準）],[品質規格（検査頻度）],[製造工程図（文字）],"
		xSql = xSql & "ＡＳＰ規格書システム連携フラグ,ﾕｰｻﾞID,更新日付 "
		xSql = xSql & "FROM WM_FDB商品情報_品質詳細2 WHERE SESSIONID = '" & Session.SessionID & "' "
		xSql = xSql & "AND 作成日時 = '" & agstrWkTime & "'"
		call xDebugLog("crwcommon.asp","afInsUpdWorkTtoMasterT",3,"","","",xSql) '★★★デバッグログ
		objConn.execute xSql
		if err<>0 then
			objConn.RollbackTrans
			call csOutputLogTxt(err.number, "afInsUpdWorkTtoMasterT(crwcommon.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf020")
			call xDebugLog("crwcommon.asp","afInsUpdWorkTtoMasterT",2,"","","",xSql) '★★★デバッグログ
			exit function
		end if
		'L_ﾛｸﾞに登録
		call csInsLog(0,xSql,1,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
	end select
	'⑪内訳情報
	xSql = "SELECT * FROM WM_FDB内訳情報 "
	xSql = xSql & "WHERE SESSIONID = '" & Session.SessionID & "' "
	xSql = xSql & "AND 作成日時 = '" & agstrWkTime & "'"
	xResult = cfMkArraySearchData(xSql,xTemp,xData,false)
	select case xResult
	case SQL_NG			'異常終了
		objConn.RollbackTrans
		call csOutputLogTxt(err.number, "afInsUpdWorkTtoMasterT(crwcommon.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf020")
		exit function	
	case SQL_DATA_NONE	'データ無し
'食の安心二次対応 Start
		'TMP Delete
		if xTmpDeleteCount > 0 then
			xSql = "DELETE FROM TMP_FDB内訳情報 "
			xSql = xSql & "WHERE 業者CD=" & xTmpDelete(0,0)
			xSql = xSql & "  AND 企業CD=" & xTmpDelete(1,0)
			xSql = xSql & "  AND メーカーコード='" & xTmpDelete(2,0) & "'"
			xSql = xSql & "  AND メーカープライベートコード='" & xTmpDelete(3,0) & "'"
			xSql = xSql & "  AND 共通商品コード='" & xTmpDelete(4,0) & "'"
			xSql = xSql & "  AND 作成日時='" & xTmpDelete(5,0) & "'"
			call xDebugLog("crwcommon.asp","afInsUpdWorkTtoMasterT",3,Request("wkMakerCd"),Request("wkMakerPrvCd"),Request("wkCmGoodsCd"),xSql) '★★★デバッグログ
			objConn.execute xSql
			Response.Write err.description
			if err<>0 then
				objConn.RollbackTrans
				call csOutputLogTxt(err.number, "afInsUpdWorkTtoMasterT(crwcommon.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf020")
				call xDebugLog("crwcommon.asp","afInsUpdWorkTtoMasterT",2,Request("wkMakerCd"),Request("wkMakerPrvCd"),Request("wkCmGoodsCd"),xSql) '★★★デバッグログ
				exit function
			end if
		end if
		'いったんDelete
		xSql = ""
		if agblTblFlg=1 then
			xSql = "DELETE FROM M_FDB内訳情報_企業 "
			xSql = xSql & "WHERE 企業CD=" & agstrGyosyaCd
		else
			xSql = "DELETE FROM M_FDB内訳情報 "
			xSql = xSql & "WHERE 業者CD=" & agstrGyosyaCd
		end if
		xSql = xSql & " AND メーカーコード='" & Request("wkMakerCd") & "'"
		xSql = xSql & " AND メーカープライベートコード='" & Request("wkMakerPrvCd") & "'"
		xSql = xSql & " AND 共通商品コード='" & Request("wkCmGoodsCd") & "'"
		call xDebugLog("crwcommon.asp","afInsUpdWorkTtoMasterT",3,Request("wkMakerCd"),Request("wkMakerPrvCd"),Request("wkCmGoodsCd"),xSql) '★★★デバッグログ
		objConn.execute xSql
		if err<>0 then
			objConn.RollbackTrans
			call csOutputLogTxt(err.number, "afInsUpdWorkTtoMasterT(crwcommon.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf020")
			call xDebugLog("crwcommon.asp","afInsUpdWorkTtoMasterT",2,Request("wkMakerCd"),Request("wkMakerPrvCd"),Request("wkCmGoodsCd"),xSql) '★★★デバッグログ
			exit function
		end if
'食の安心二次対応 End
	case SQL_SUCCESS	'データ有り
		'TMP Delete
		if xTmpDeleteCount > 0 then
			xSql = "DELETE FROM TMP_FDB内訳情報 "
			xSql = xSql & "WHERE 業者CD=" & xTmpDelete(0,0)
			xSql = xSql & "  AND 企業CD=" & xTmpDelete(1,0)
			xSql = xSql & "  AND メーカーコード='" & xTmpDelete(2,0) & "'"
			xSql = xSql & "  AND メーカープライベートコード='" & xTmpDelete(3,0) & "'"
			xSql = xSql & "  AND 共通商品コード='" & xTmpDelete(4,0) & "'"
			xSql = xSql & "  AND 作成日時='" & xTmpDelete(5,0) & "'"
			call xDebugLog("crwcommon.asp","afInsUpdWorkTtoMasterT",3,Request("wkMakerCd"),Request("wkMakerPrvCd"),Request("wkCmGoodsCd"),xSql) '★★★デバッグログ
			objConn.execute xSql
			Response.Write err.description
			if err<>0 then
				objConn.RollbackTrans
				call csOutputLogTxt(err.number, "afInsUpdWorkTtoMasterT(crwcommon.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf020")
				call xDebugLog("crwcommon.asp","afInsUpdWorkTtoMasterT",2,Request("wkMakerCd"),Request("wkMakerPrvCd"),Request("wkCmGoodsCd"),xSql) '★★★デバッグログ
				exit function
			end if
		end if
		'いったんDelete
		xSql = ""
		if agblTblFlg=1 then
			xSql = "DELETE FROM M_FDB内訳情報_企業 "
			xSql = xSql & "WHERE 企業CD=" & agstrGyosyaCd
		else
			xSql = "DELETE FROM M_FDB内訳情報 "
			xSql = xSql & "WHERE 業者CD=" & agstrGyosyaCd
		end if
		xSql = xSql & " AND メーカーコード='" & Request("wkMakerCd") & "'"
		xSql = xSql & " AND メーカープライベートコード='" & Request("wkMakerPrvCd") & "'"
		xSql = xSql & " AND 共通商品コード='" & Request("wkCmGoodsCd") & "'"
		call xDebugLog("crwcommon.asp","afInsUpdWorkTtoMasterT",3,Request("wkMakerCd"),Request("wkMakerPrvCd"),Request("wkCmGoodsCd"),xSql) '★★★デバッグログ
		objConn.execute xSql
		if err<>0 then
			objConn.RollbackTrans
			call csOutputLogTxt(err.number, "afInsUpdWorkTtoMasterT(crwcommon.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf020")
			call xDebugLog("crwcommon.asp","afInsUpdWorkTtoMasterT",2,Request("wkMakerCd"),Request("wkMakerPrvCd"),Request("wkCmGoodsCd"),xSql) '★★★デバッグログ
			exit function
		end if
		if agblTblFlg=1 then
			xSql = "INSERT INTO M_FDB内訳情報_企業 "
		else
			xSql = "INSERT INTO M_FDB内訳情報 "
		end if
		xSql = xSql & "SELECT "
		xSql = xSql & "業者CD, メーカーコード区分, メーカーコード, メーカープライベートコード, 共通商品コード, "
        xSql = xSql & "内訳商品のメーカープライベートコード, 内訳商品の共通商品コード, 個入数, [登録・更新・削除区分], ﾕｰｻﾞID, 更新日付 "
		xSql = xSql & "FROM WM_FDB内訳情報 WHERE SESSIONID = '" & Session.SessionID & "' "
		xSql = xSql & "AND 作成日時 = '" & agstrWkTime & "'"
		call xDebugLog("crwcommon.asp","afInsUpdWorkTtoMasterT",3,"","","",xSql) '★★★デバッグログ
		objConn.execute xSql
		if err<>0 then
			objConn.RollbackTrans
			call csOutputLogTxt(err.number, "afInsUpdWorkTtoMasterT(crwcommon.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf020")
			call xDebugLog("crwcommon.asp","afInsUpdWorkTtoMasterT",2,"","","",xSql) '★★★デバッグログ
			exit function
		end if
		'L_ﾛｸﾞに登録
		call csInsLog(0,xSql,1,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
	end select
	'⑫画像情報
	xSql = "SELECT * FROM WM_FDB画像情報 "
	xSql = xSql & "WHERE SESSIONID = '" & Session.SessionID & "' "
	xSql = xSql & "AND 作成日時 = '" & agstrWkTime & "'"
	xResult = cfMkArraySearchData(xSql,xTemp,xData,false)
	select case xResult
	case SQL_NG			'異常終了
		objConn.RollbackTrans
		call csOutputLogTxt(err.number, "afInsUpdWorkTtoMasterT(crwcommon.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf020")
		exit function	
	case SQL_DATA_NONE	'データ無し
		if agblTblFlg=1 then
			xSql = "DELETE FROM M_FDB画像情報_企業 "
			xSql = xSql & "WHERE 企業CD=" & agstrGyosyaCd
		else
			xSql = "DELETE FROM M_FDB画像情報 "
			xSql = xSql & "WHERE 業者CD=" & agstrGyosyaCd
		end if
		xSql = xSql & " AND メーカーコード='" & Request("wkMakerCd") & "'"
		xSql = xSql & " AND メーカープライベートコード='" & Request("wkMakerPrvCd") & "'"
		xSql = xSql & " AND 共通商品コード='" & Request("wkCmGoodsCd") & "'"
		call xDebugLog("crwcommon.asp","afInsUpdWorkTtoMasterT",3,Request("wkMakerCd"),Request("wkMakerPrvCd"),Request("wkCmGoodsCd"),xSql) '★★★デバッグログ
		objConn.execute xSql
		if err<>0 then
			objConn.RollbackTrans
			call csOutputLogTxt(err.number, "afInsUpdWorkTtoMasterT(crwcommon.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf020")
			call xDebugLog("crwcommon.asp","afInsUpdWorkTtoMasterT",2,Request("wkMakerCd"),Request("wkMakerPrvCd"),Request("wkCmGoodsCd"),xSql) '★★★デバッグログ
			exit function
		end if
	case SQL_SUCCESS	'データ有り
		'TMP Delete
		if xTmpDeleteCount > 0 then
			xSql = "DELETE FROM TMP_FDB画像情報 "
			xSql = xSql & "WHERE 業者CD=" & xTmpDelete(0,0)
			xSql = xSql & "  AND 企業CD=" & xTmpDelete(1,0)
			xSql = xSql & "  AND メーカーコード='" & xTmpDelete(2,0) & "'"
			xSql = xSql & "  AND メーカープライベートコード='" & xTmpDelete(3,0) & "'"
			xSql = xSql & "  AND 共通商品コード='" & xTmpDelete(4,0) & "'"
			xSql = xSql & "  AND 作成日時='" & xTmpDelete(5,0) & "'"
			call xDebugLog("crwcommon.asp","afInsUpdWorkTtoMasterT",3,Request("wkMakerCd"),Request("wkMakerPrvCd"),Request("wkCmGoodsCd"),xSql) '★★★デバッグログ
			objConn.execute xSql
			Response.Write err.description
			if err<>0 then
				objConn.RollbackTrans
				call csOutputLogTxt(err.number, "afInsUpdWorkTtoMasterT(crwcommon.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf020")
				call xDebugLog("crwcommon.asp","afInsUpdWorkTtoMasterT",2,Request("wkMakerCd"),Request("wkMakerPrvCd"),Request("wkCmGoodsCd"),xSql) '★★★デバッグログ
				exit function
			end if
		end if
		'いったんDelete
		xSql = ""
		if agblTblFlg=1 then
			xSql = "DELETE FROM M_FDB画像情報_企業 "
			xSql = xSql & "WHERE 企業CD=" & agstrGyosyaCd
		else
			xSql = "DELETE FROM M_FDB画像情報 "
			xSql = xSql & "WHERE 業者CD=" & agstrGyosyaCd
		end if
		xSql = xSql & " AND メーカーコード='" & Request("wkMakerCd") & "'"
		xSql = xSql & " AND メーカープライベートコード='" & Request("wkMakerPrvCd") & "'"
		xSql = xSql & " AND 共通商品コード='" & Request("wkCmGoodsCd") & "'"
		call xDebugLog("crwcommon.asp","afInsUpdWorkTtoMasterT",3,Request("wkMakerCd"),Request("wkMakerPrvCd"),Request("wkCmGoodsCd"),xSql) '★★★デバッグログ
		objConn.execute xSql
		if err<>0 then
			objConn.RollbackTrans
			call csOutputLogTxt(err.number, "afInsUpdWorkTtoMasterT(crwcommon.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf020")
			call xDebugLog("crwcommon.asp","afInsUpdWorkTtoMasterT",2,Request("wkMakerCd"),Request("wkMakerPrvCd"),Request("wkCmGoodsCd"),xSql) '★★★デバッグログ
			exit function
		end if
		if agblTblFlg=1 then
			xSql = "INSERT INTO M_FDB画像情報_企業 "
		else
			xSql = "INSERT INTO M_FDB画像情報 "
		end if
		xSql = xSql & "SELECT 業者CD,メーカーコード区分,メーカーコード,メーカープライベートコード,共通商品コード,画像区分,"
		xSql = xSql & "[棚割サイズ＜幅＞],[棚割サイズ＜高さ＞],[棚割サイズ＜奥行＞],[フック穴位置X],[フック穴位置Y],[フック穴サイズ],"
		xSql = xSql & "[フック穴サイズ単位],[圧縮率＜幅＞],[圧縮率＜高さ＞],[圧縮率＜奥行＞],[上商品重なりサイズ],[下商品重なりサイズ],"
		xSql = xSql & "[重なり形式],[重なり＜幅＞],[重なり＜高さ＞],[重なり＜奥行＞],[重なり単位],[商品説明],[商品画像取込URL],"
		xSql = xSql & "[高精細画像情報],[画像使用上の注意],[画像登録更新日],[画像ファイル],[拡張子],[登録・更新・削除区分],ﾕｰｻﾞID,更新日付 "
		xSql = xSql & "FROM WM_FDB画像情報 WHERE SESSIONID = '" & Session.SessionID & "' "
		xSql = xSql & "AND 作成日時 = '" & agstrWkTime & "'"
		call xDebugLog("crwcommon.asp","afInsUpdWorkTtoMasterT",3,"","","",xSql) '★★★デバッグログ
		objConn.execute xSql
		if err<>0 then
			objConn.RollbackTrans
			call csOutputLogTxt(err.number, "afInsUpdWorkTtoMasterT(crwcommon.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf020")
			call xDebugLog("crwcommon.asp","afInsUpdWorkTtoMasterT",2,"","","",xSql) '★★★デバッグログ
			exit function
		end if
		'L_ﾛｸﾞに登録
		call csInsLog(0,xSql,1,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
	end select

	'⑬ASPIT使用期間
	xSql = "SELECT * FROM WM_FDBASPIT使用期間 "
	xSql = xSql & "WHERE SESSIONID = '" & Session.SessionID & "' "
	xSql = xSql & "AND 作成日時 = '" & agstrWkTime & "'"
	xResult = cfMkArraySearchData(xSql,xTemp,xData,false)
	select case xResult
	case SQL_NG			'異常終了
		objConn.RollbackTrans
		call csOutputLogTxt(err.number, "afInsUpdWorkTtoMasterT(crwcommon.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf020")
		exit function	
	case SQL_DATA_NONE	'データ無し
		if agblTblFlg=1 then
			xSql = "INSERT INTO M_FDBASPIT使用期間_企業 "
		else
			xSql = "INSERT INTO M_FDBASPIT使用期間 "
		end if
		xSql = xSql & "SELECT "
		xSql = xSql & "業者CD, メーカーコード, メーカープライベートコード, 共通商品コード, "
		xSql = xSql & "'" & left(agstrWkTime,10) & "', '9999/99/99',添付ファイル備考,添付ファイル,添付ファイル_拡張子, ﾕｰｻﾞID, 更新日付 "
        xSql = xSql & "FROM WM_FDBASPIT使用期間 WHERE SESSIONID = '" & Session.SessionID & "' "
		xSql = xSql & "AND 作成日時 = '" & agstrWkTime & "'"
		call xDebugLog("crwcommon.asp","afInsUpdWorkTtoMasterT",3,"","","",xSql) '★★★デバッグログ
		objConn.execute xSql
		if err<>0 then
			objConn.RollbackTrans
			call csOutputLogTxt(err.number, "afInsUpdWorkTtoMasterT(crwcommon.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf020")
			call xDebugLog("crwcommon.asp","afInsUpdWorkTtoMasterT",2,"","","",xSql) '★★★デバッグログ
			exit function
		end if
		'L_ﾛｸﾞに登録
		call csInsLog(0,xSql,1,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
	case SQL_SUCCESS	'データ有り
		'TMP Delete
		if xTmpDeleteCount > 0 then
			xSql = "DELETE FROM TMP_FDBASPIT使用期間 "
			xSql = xSql & "WHERE 業者CD=" & xTmpDelete(0,0)
			xSql = xSql & "  AND 企業CD=" & xTmpDelete(1,0)
			xSql = xSql & "  AND メーカーコード='" & xTmpDelete(2,0) & "'"
			xSql = xSql & "  AND メーカープライベートコード='" & xTmpDelete(3,0) & "'"
			xSql = xSql & "  AND 共通商品コード='" & xTmpDelete(4,0) & "'"
			xSql = xSql & "  AND 作成日時='" & xTmpDelete(5,0) & "'"
			call xDebugLog("crwcommon.asp","afInsUpdWorkTtoMasterT",3,Request("wkMakerCd"),Request("wkMakerPrvCd"),Request("wkCmGoodsCd"),xSql) '★★★デバッグログ
			objConn.execute xSql
			Response.Write err.description
			if err<>0 then
				objConn.RollbackTrans
				call csOutputLogTxt(err.number, "afInsUpdWorkTtoMasterT(crwcommon.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf020")
				call xDebugLog("crwcommon.asp","afInsUpdWorkTtoMasterT",2,Request("wkMakerCd"),Request("wkMakerPrvCd"),Request("wkCmGoodsCd"),xSql) '★★★デバッグログ
				exit function
			end if
		end if
		'いったんDelete
		xSql = ""
		if agblTblFlg=1 then
			xSql = "DELETE FROM M_FDBASPIT使用期間_企業 "
			xSql = xSql & "WHERE 企業CD=" & agstrGyosyaCd
		else
			xSql = "DELETE FROM M_FDBASPIT使用期間 "
			xSql = xSql & "WHERE 業者CD=" & agstrGyosyaCd
		end if
		xSql = xSql & " AND メーカーコード='" & Request("wkMakerCd") & "'"
		xSql = xSql & " AND メーカープライベートコード='" & Request("wkMakerPrvCd") & "'"
		xSql = xSql & " AND 共通商品コード='" & Request("wkCmGoodsCd") & "'"
		call xDebugLog("crwcommon.asp","afInsUpdWorkTtoMasterT",3,Request("wkMakerCd"),Request("wkMakerPrvCd"),Request("wkCmGoodsCd"),xSql) '★★★デバッグログ
		objConn.execute xSql
		if err<>0 then
			objConn.RollbackTrans
			call csOutputLogTxt(err.number, "afInsUpdWorkTtoMasterT(crwcommon.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf020")
			call xDebugLog("crwcommon.asp","afInsUpdWorkTtoMasterT",2,Request("wkMakerCd"),Request("wkMakerPrvCd"),Request("wkCmGoodsCd"),xSql) '★★★デバッグログ
			exit function
		end if
		if agblTblFlg=1 then
			xSql = "INSERT INTO M_FDBASPIT使用期間_企業 "
		else
			xSql = "INSERT INTO M_FDBASPIT使用期間 "
		end if
		xSql = xSql & "SELECT "
		xSql = xSql & "業者CD, メーカーコード, メーカープライベートコード, 共通商品コード, "
		xSql = xSql & "case when ASPIT使用開始日<>'' then ASPIT使用開始日 else '0000/00/00' end, "
        xSql = xSql & "case when ASPIT使用終了日<>'' then ASPIT使用終了日 else '9999/99/99' end, "
		xSql = xSql & "添付ファイル備考, 添付ファイル, 添付ファイル_拡張子, ﾕｰｻﾞID, 更新日付 "
		xSql = xSql & "FROM WM_FDBASPIT使用期間 WHERE SESSIONID = '" & Session.SessionID & "' "
		xSql = xSql & "AND 作成日時 = '" & agstrWkTime & "'"
		call xDebugLog("crwcommon.asp","afInsUpdWorkTtoMasterT",3,"","","",xSql) '★★★デバッグログ
		objConn.execute xSql
		if err<>0 then
			objConn.RollbackTrans
			call csOutputLogTxt(err.number, "afInsUpdWorkTtoMasterT(crwcommon.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf020")
			call xDebugLog("crwcommon.asp","afInsUpdWorkTtoMasterT",2,"","","",xSql) '★★★デバッグログ
			exit function
		end if
		'L_ﾛｸﾞに登録
		call csInsLog(0,xSql,1,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
	end select

	'⑭ﾒｰｶｰ登録商品
	if cstr(SESSION("wk_ComType")) = CON_MAKERKBN or agKanrenUserID<>"" then
		xSql = "SELECT * FROM WM_FDBﾒｰｶｰ登録商品_IN "
		xSql = xSql & "WHERE SESSIONID = '" & Session.SessionID & "' "
		xSql = xSql & "AND 作成日時 = '" & agstrWkTime & "'"
		xResult = cfMkArraySearchData(xSql,xTemp,xData,false)
		select case xResult
		case SQL_NG			'異常終了
			objConn.RollbackTrans
			call csOutputLogTxt(err.number, "afInsUpdWorkTtoMasterT(crwcommon.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf020")
			exit function	
		case SQL_DATA_NONE	'データ無し
			xSql = ""
			xSql = "DELETE FROM M_FDBﾒｰｶｰ登録商品_IN "
			xSql = xSql & "WHERE ASPITﾒｰｶｰCD=" & agAspitMakerCD
			xSql = xSql & " AND メーカーコード='" & Request("wkMakerCd") & "'"
			xSql = xSql & " AND メーカープライベートコード='" & Request("wkMakerPrvCd") & "'"
			xSql = xSql & " AND 共通商品コード='" & Request("wkCmGoodsCd") & "'"
			call xDebugLog("crwcommon.asp","afInsUpdWorkTtoMasterT",3,Request("wkMakerCd"),Request("wkMakerPrvCd"),Request("wkCmGoodsCd"),xSql) '★★★デバッグログ
			objConn.execute xSql
			if err<>0 then
				objConn.RollbackTrans
				call csOutputLogTxt(err.number, "afInsUpdWorkTtoMasterT(crwcommon.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf020")
				call xDebugLog("crwcommon.asp","afInsUpdWorkTtoMasterT",2,Request("wkMakerCd"),Request("wkMakerPrvCd"),Request("wkCmGoodsCd"),xSql) '★★★デバッグログ
				exit function
			end if
		case SQL_SUCCESS	'データ有り
			'TMP Delete
			if xTmpDeleteCount > 0 then
				xSql = "DELETE FROM TMP_FDBﾒｰｶｰ登録商品_IN "
				xSql = xSql & "WHERE ASPITﾒｰｶｰCD=" & agAspitMakerCD
				xSql = xSql & "  AND メーカーコード='" & xTmpDelete(2,0) & "'"
				xSql = xSql & "  AND メーカープライベートコード='" & xTmpDelete(3,0) & "'"
				xSql = xSql & "  AND 共通商品コード='" & xTmpDelete(4,0) & "'"
			    xSql = xSql & "  AND 作成日時='" & xTmpDelete(5,0) & "'"
				call xDebugLog("crwcommon.asp","afInsUpdWorkTtoMasterT",3,Request("wkMakerCd"),Request("wkMakerPrvCd"),Request("wkCmGoodsCd"),xSql) '★★★デバッグログ
				objConn.execute xSql
				Response.Write err.description
				if err<>0 then
					objConn.RollbackTrans
					call csOutputLogTxt(err.number, "afInsUpdWorkTtoMasterT(crwcommon.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf020")
					call xDebugLog("crwcommon.asp","afInsUpdWorkTtoMasterT",2,Request("wkMakerCd"),Request("wkMakerPrvCd"),Request("wkCmGoodsCd"),xSql) '★★★デバッグログ
					exit function
				end if
			end if
			'いったんDelete
			xSql = ""
			xSql = "DELETE FROM M_FDBﾒｰｶｰ登録商品_IN "
			xSql = xSql & "WHERE ASPITﾒｰｶｰCD=" & agAspitMakerCD
			xSql = xSql & " AND メーカーコード='" & Request("wkMakerCd") & "'"
			xSql = xSql & " AND メーカープライベートコード='" & Request("wkMakerPrvCd") & "'"
			xSql = xSql & " AND 共通商品コード='" & Request("wkCmGoodsCd") & "'"
			call xDebugLog("crwcommon.asp","afInsUpdWorkTtoMasterT",3,Request("wkMakerCd"),Request("wkMakerPrvCd"),Request("wkCmGoodsCd"),xSql) '★★★デバッグログ
			objConn.execute xSql
			if err<>0 then
				objConn.RollbackTrans
				call csOutputLogTxt(err.number, "afInsUpdWorkTtoMasterT(crwcommon.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf020")
				call xDebugLog("crwcommon.asp","afInsUpdWorkTtoMasterT",2,Request("wkMakerCd"),Request("wkMakerPrvCd"),Request("wkCmGoodsCd"),xSql) '★★★デバッグログ
				exit function
			end if
			xSql = "INSERT INTO M_FDBﾒｰｶｰ登録商品_IN "
			xSql = xSql & "SELECT "
			xSql = xSql & "ASPITﾒｰｶｰCD, メーカーコード, メーカープライベートコード, 共通商品コード, "
			xSql = xSql & "指定業者CD, 非公開ﾌﾗｸﾞ,ﾌｧｲﾈｯﾄﾌﾗｸﾞ,品質非公開ﾌﾗｸﾞ,価格非公開ﾌﾗｸﾞ,ﾕｰｻﾞID, 更新日付 "
			xSql = xSql & "FROM WM_FDBﾒｰｶｰ登録商品_IN WHERE SESSIONID = '" & Session.SessionID & "' "
			xSql = xSql & "AND 作成日時 = '" & agstrWkTime & "'"
			call xDebugLog("crwcommon.asp","afInsUpdWorkTtoMasterT",3,"","","",xSql) '★★★デバッグログ
			objConn.execute xSql
			if err<>0 then
				objConn.RollbackTrans
				call csOutputLogTxt(err.number, "afInsUpdWorkTtoMasterT(crwcommon.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf020")
				call xDebugLog("crwcommon.asp","afInsUpdWorkTtoMasterT",2,"","","",xSql) '★★★デバッグログ
				exit function
			end if
			'L_ﾛｸﾞに登録
			call csInsLog(0,xSql,1,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
		end select
	end if
	
	'⑮FDB公開商品
	if cstr(SESSION("wk_ComType")) = CON_MAKERKBN or agKanrenUserID<>"" then
		xSql = "SELECT * FROM WM_FDB公開商品設定 "
		xSql = xSql & "WHERE SESSIONID = '" & Session.SessionID & "' "
		xSql = xSql & "AND 作成日時 = '" & agstrWkTime & "'"
		xResult = cfMkArraySearchData(xSql,xTemp,xData,false)
		select case xResult
		case SQL_NG			'異常終了
			objConn.RollbackTrans
			call csOutputLogTxt(err.number, "afInsUpdWorkTtoMasterT(crwcommon.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf020")
			exit function	
		case SQL_DATA_NONE	'データ無し
			xSql = ""
			xSql = "DELETE FROM M_FDB公開商品設定 "
			if cstr(SESSION("wk_ComType")) = CON_MAKERKBN then
				xSql = xSql & " WHERE 業者CD=0 AND 企業CD=0 " 'メーカーのときは企業全体設定のみ削除
			else
				xSql = xSql & " WHERE 業者CD=0 " '業者のときは企業設定を全部削除
			end if
			xSql = xSql & " AND メーカーコード='" & Request("wkMakerCd") & "'"
			xSql = xSql & " AND メーカープライベートコード='" & Request("wkMakerPrvCd") & "'"
			xSql = xSql & " AND 共通商品コード='" & Request("wkCmGoodsCd") & "'"
			call xDebugLog("crwcommon.asp","afInsUpdWorkTtoMasterT",3,Request("wkMakerCd"),Request("wkMakerPrvCd"),Request("wkCmGoodsCd"),xSql) '★★★デバッグログ
			objConn.execute xSql
			if err<>0 then
				objConn.RollbackTrans
				call csOutputLogTxt(err.number, "afInsUpdWorkTtoMasterT(crwcommon.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf020")
				call xDebugLog("crwcommon.asp","afInsUpdWorkTtoMasterT",2,Request("wkMakerCd"),Request("wkMakerPrvCd"),Request("wkCmGoodsCd"),xSql) '★★★デバッグログ
				exit function
			end if
		case SQL_SUCCESS	'データ有り
			'TMP Delete
			if xTmpDeleteCount > 0 then
				xSql = "DELETE FROM TMP_FDB公開商品設定 "
				xSql = xSql & "WHERE 業者CD=" & xTmpDelete(0,0)
				xSql = xSql & "  AND 企業CD=" & xTmpDelete(1,0)
				xSql = xSql & "  AND メーカーコード='" & xTmpDelete(2,0) & "'"
				xSql = xSql & "  AND メーカープライベートコード='" & xTmpDelete(3,0) & "'"
				xSql = xSql & "  AND 共通商品コード='" & xTmpDelete(4,0) & "'"
			    xSql = xSql & "  AND 作成日時='" & xTmpDelete(5,0) & "'"
				call xDebugLog("crwcommon.asp","afInsUpdWorkTtoMasterT",3,Request("wkMakerCd"),Request("wkMakerPrvCd"),Request("wkCmGoodsCd"),xSql) '★★★デバッグログ
				objConn.execute xSql
				Response.Write err.description
				if err<>0 then
					objConn.RollbackTrans
					call csOutputLogTxt(err.number, "afInsUpdWorkTtoMasterT(crwcommon.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf020")
					call xDebugLog("crwcommon.asp","afInsUpdWorkTtoMasterT",2,Request("wkMakerCd"),Request("wkMakerPrvCd"),Request("wkCmGoodsCd"),xSql) '★★★デバッグログ
					exit function
				end if
			end if
			'いったんDelete
			xSql = ""
			xSql = "DELETE FROM M_FDB公開商品設定 "
			if cstr(SESSION("wk_ComType")) = CON_MAKERKBN then
				xSql = xSql & " WHERE 業者CD=0 AND 企業CD=0 " 'メーカーのときは企業全体設定のみ削除
			else
				xSql = xSql & " WHERE 業者CD=0 " '業者のときは企業設定を全部削除
			end if
			xSql = xSql & " AND メーカーコード='" & Request("wkMakerCd") & "'"
			xSql = xSql & " AND メーカープライベートコード='" & Request("wkMakerPrvCd") & "'"
			xSql = xSql & " AND 共通商品コード='" & Request("wkCmGoodsCd") & "'"
			call xDebugLog("crwcommon.asp","afInsUpdWorkTtoMasterT",3,Request("wkMakerCd"),Request("wkMakerPrvCd"),Request("wkCmGoodsCd"),xSql) '★★★デバッグログ
			objConn.execute xSql
			if err<>0 then
				objConn.RollbackTrans
				call csOutputLogTxt(err.number, "afInsUpdWorkTtoMasterT(crwcommon.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf020")
				call xDebugLog("crwcommon.asp","afInsUpdWorkTtoMasterT",2,Request("wkMakerCd"),Request("wkMakerPrvCd"),Request("wkCmGoodsCd"),xSql) '★★★デバッグログ
				exit function
			end if
			xSql = "INSERT INTO M_FDB公開商品設定 "
			xSql = xSql & "SELECT "
			xSql = xSql & "仕入先CD, 企業CD, 業者CD, メーカーコード, メーカープライベートコード, 共通商品コード, "
			xSql = xSql & "品質非公開ﾌﾗｸﾞ,価格非公開ﾌﾗｸﾞ,ﾕｰｻﾞID, 更新日付 "
			
			xSql = xSql & "FROM WM_FDB公開商品設定 WHERE SESSIONID = '" & Session.SessionID & "' "
			xSql = xSql & "AND 作成日時 = '" & agstrWkTime & "'"
			call xDebugLog("crwcommon.asp","afInsUpdWorkTtoMasterT",3,"","","",xSql) '★★★デバッグログ
			objConn.execute xSql
			if err<>0 then
				objConn.RollbackTrans
				call csOutputLogTxt(err.number, "afInsUpdWorkTtoMasterT(crwcommon.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf020")
				call xDebugLog("crwcommon.asp","afInsUpdWorkTtoMasterT",2,"","","",xSql) '★★★デバッグログ
				exit function
			end if
			'L_ﾛｸﾞに登録
			call csInsLog(0,xSql,1,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
		end select
	end if

	'**ﾜｰｸﾃｰﾌﾞﾙ削除
	for xIdx = 0 to 15
		if xIdx = 14 and (cstr(SESSION("wk_ComType")) <> CON_MAKERKBN and agKanrenUserID="") then
			exit for
		elseif xIdx = 15 and (cstr(SESSION("wk_ComType")) <> CON_MAKERKBN and agKanrenUserID="") then
			exit for
		end if
		xSql = ""
		xSql = "DELETE FROM W" & agTableName(xIdx)
		xSql = xSql & " WHERE SESSIONID='" & Session.SessionID & "' "
		xSql = xSql & "AND 作成日時='" & agstrWkTime & "'"
		call xDebugLog("crwcommon.asp","afInsUpdWorkTtoMasterT",3,"","","",xSql) '★★★デバッグログ
		objConn.execute xSql
		if err<>0 then
			objConn.RollbackTrans
			call csOutputLogTxt(err.number, "afInsUpdWorkTtoMasterT(crwcommon.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf020")
			call xDebugLog("crwcommon.asp","afInsUpdWorkTtoMasterT",2,"","","",xSql) '★★★デバッグログ
			exit function
		end if
	next
	
	'⑮商品情報関連
	if SESSION("PROCID")="FMF025" and Request("GCd")<>"" and Trim(CStr(Request("GCd")))<>"0" then
		xSql = "SELECT * FROM M_FDB商品関連_企業"
		xSql = xSql & " WHERE 業者CD = " & Request("GCd")
		xSql = xSql & " AND 企業CD = " & SESSION("Wk_ComCd")
		xSql = xSql & " AND 業者食材CD = '" & Request("GSyokuzaiCd") & "'"
		xResult = cfMkArraySearchData(xSql,xTemp,xData,false)
		select case xResult
		case SQL_NG			'異常終了
			objConn.RollbackTrans
			call csOutputLogTxt(err.number, "afInsUpdWorkTtoMasterT(crwcommon.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf020")
			exit function	
		case SQL_DATA_NONE	'データ無し
			'INSERT
			xSql = "INSERT INTO M_FDB商品関連_企業"
			xSql = xSql & " ( 業者CD, 企業CD, 業者食材CD, メーカーコード, "
			xSql = xSql & " メーカープライベートコード, 共通商品コード,ITFコード,"
			xSql = xSql & " FDBFLG, ﾕｰｻﾞID, 更新日付)"
			xSql = xSql & " VALUES ( " & Request("GCd") & ", " & SESSION("Wk_ComCd") & ","
			xSql = xSql & " '" & Request("GSyokuzaiCd") & "', '" & Request("wkMakerCd") & "',"
			xSql = xSql & " '" & Request("wkMakerPrvCd") & "', '" & Request("wkCmGoodsCd") & "',"
			xSql = xSql & " '" & agstrSelectITF & "', " & 0 & ",'" & SESSION("LogonID") & "','" & agstrWkTime & "')"
		case SQL_SUCCESS
			'UPDATE
			xSql = "UPDATE M_FDB商品関連_企業"	
			xSql = xSql & " SET ITFコード = '" & agstrSelectITF & "'"
			xSql = xSql & " ,ﾕｰｻﾞID = '" & SESSION("LogonID") & "'"
			xSql = xSql & " ,更新日付 = '" & agstrWkTime & "'"
			xSql = xSql & " WHERE 業者CD = " & Request("GCd")
			xSql = xSql & " AND 企業CD = " & SESSION("Wk_ComCd")
			xSql = xSql & " AND 業者食材CD = '" & Request("GSyokuzaiCd") & "'"
		end select
		call xDebugLog("crwcommon.asp","afInsUpdWorkTtoMasterT",3,Request("wkMakerCd"),Request("wkMakerPrvCd"),Request("wkCmGoodsCd"),xSql) '★★★デバッグログ
		objConn.execute xSql
		if err<>0 then
			objConn.RollbackTrans
			call csOutputLogTxt(err.number, "afInsUpdWorkTtoMasterT(crwcommon.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf020")
			call xDebugLog("crwcommon.asp","afInsUpdWorkTtoMasterT",2,Request("wkMakerCd"),Request("wkMakerPrvCd"),Request("wkCmGoodsCd"),xSql) '★★★デバッグログ
			exit function
		end if
	end if
	
	objConn.CommitTrans
	call xDebugLog("crwcommon.asp","afInsUpdWorkTtoMasterT",1,"","","","") '★★★デバッグログ
		
	'操作監視履歴(登録終了)
	If PG_KANSHI="ON" Then
		Call cfSrchWriteEndLog(False, xSousaDate)
	End If
	
	afInsUpdWorkTtoMasterT = true

End Function
%>

<%
Function afUpdKosinbi()
'************************************************************************
'*  関数名　　: afUpdKosinbi() 
'*  版数　　　: 001
'*  機能概要　: ○○情報の更新日をUpdate
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2008/11/20 Rev 8.11.20 新規作成  by 土井
'************************************************************************
Dim xSql
Dim xTemp
Dim xResult
Dim xDataBefore()
Dim xDataAfter()
Dim xIdx
Dim xKihonUpdF
Dim xJokenUpdF
Dim xEiyoUpdF

	xKihonUpdF = 0
	xJokenUpdF = 0
	xEiyoUpdF = 0
	
	afUpdKosinbi = false
	
	on error resume next

  '*基本情報が前回と更新されているかチェック
	xSql = afSelectSQL(1,"M_FDB商品情報_商品基本他")
	xResult = cfMkArraySearchData(xSql,xTemp,xDataBefore,false)
	select case xResult
	case SQL_SUCCESS
		xSql = afSelectSQL(1,"WM_FDB商品情報_商品基本他")
		xSql = xSql & " AND SESSIONID='" & Session.SessionID & "'"
		xSql = xSql & " AND 作成日時='" & agstrWkTime & "'"
		xResult = cfMkArraySearchData(xSql,xTemp,xDataAfter,false)
		select case xResult
		case SQL_SUCCESS
			for xIdx = 0 to ubound(xDataAfter,1)
				if isNull(xDataBefore(xIdx,0)) then xDataBefore(xIdx,0)=""
				if isNull(xDataAfter(xIdx,0)) then xDataAfter(xIdx,0)=""
				if cstr(xDataBefore(xIdx,0))<>cstr(xDataAfter(xIdx,0)) then
					xKihonUpdF = 1			
				end if
			next
		case SQL_NG
			call csOutputLogTxt(err.number, "afUpdKosinbi(crwcommon.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf020")
			call asDisplayMsg(99)
			exit function
		end select
	case SQL_NG
		call csOutputLogTxt(err.number, "afUpdKosinbi(crwcommon.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf020")
		call asDisplayMsg(99)
		exit function
	end select
	xSql = afSelectSQL(1,"M_FDB商品情報_価格他")
	xResult = cfMkArraySearchData(xSql,xTemp,xDataBefore,false)
	select case xResult
	case SQL_SUCCESS
		xSql = afSelectSQL(1,"WM_FDB商品情報_価格他")
		xSql = xSql & " AND SESSIONID='" & Session.SessionID & "'"
		xSql = xSql & " AND 作成日時='" & agstrWkTime & "'"
		xResult = cfMkArraySearchData(xSql,xTemp,xDataAfter,false)
		select case xResult
		case SQL_SUCCESS
			for xIdx = 0 to ubound(xDataAfter,1)
				if isNull(xDataBefore(xIdx,0)) then xDataBefore(xIdx,0)=""
				if isNull(xDataAfter(xIdx,0)) then xDataAfter(xIdx,0)=""
				if cstr(xDataBefore(xIdx,0))<>cstr(xDataAfter(xIdx,0)) then
					xKihonUpdF = 1			
				end if
			next
		case SQL_NG
			call csOutputLogTxt(err.number, "afUpdKosinbi(crwcommon.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf020")
			call asDisplayMsg(99)
			exit function
		end select
	case SQL_NG
		call csOutputLogTxt(err.number, "afUpdKosinbi(crwcommon.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf020")
		call asDisplayMsg(99)
		exit function
	end select
	xSql = afSelectSQL(1,"M_FDB商品情報_表示1")
	xResult = cfMkArraySearchData(xSql,xTemp,xDataBefore,false)
	select case xResult
	case SQL_SUCCESS
		xSql = afSelectSQL(1,"WM_FDB商品情報_表示1")
		xSql = xSql & " AND SESSIONID='" & Session.SessionID & "'"
		xSql = xSql & " AND 作成日時='" & agstrWkTime & "'"
		xResult = cfMkArraySearchData(xSql,xTemp,xDataAfter,false)
		select case xResult
		case SQL_SUCCESS
			for xIdx = 0 to ubound(xDataAfter,1)
				if isNull(xDataBefore(xIdx,0)) then xDataBefore(xIdx,0)=""
				if isNull(xDataAfter(xIdx,0)) then xDataAfter(xIdx,0)=""
				if cstr(xDataBefore(xIdx,0))<>cstr(xDataAfter(xIdx,0)) then
					xKihonUpdF = 1			
				end if
			next
		case SQL_NG
			call csOutputLogTxt(err.number, "afUpdKosinbi(crwcommon.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf020")
			call asDisplayMsg(99)
			exit function
		end select
	case SQL_NG
		call csOutputLogTxt(err.number, "afUpdKosinbi(crwcommon.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf020")
		call asDisplayMsg(99)
		exit function
	end select

  '*納価･条件情報が前回と更新されているかチェック
	xSql = afSelectSQL(2,"M_FDB商品情報_価格他")
	xResult = cfMkArraySearchData(xSql,xTemp,xDataBefore,false)
	select case xResult
	case SQL_SUCCESS
		xSql = afSelectSQL(2,"WM_FDB商品情報_価格他")
		xSql = xSql & " AND SESSIONID='" & Session.SessionID & "'"
		xSql = xSql & " AND 作成日時='" & agstrWkTime & "'"
		xResult = cfMkArraySearchData(xSql,xTemp,xDataAfter,false)
		select case xResult
		case SQL_SUCCESS
			for xIdx = 0 to ubound(xDataAfter,1)
				if isNull(xDataBefore(xIdx,0)) then xDataBefore(xIdx,0)=""
				if isNull(xDataAfter(xIdx,0)) then xDataAfter(xIdx,0)=""
				if cstr(xDataBefore(xIdx,0))<>cstr(xDataAfter(xIdx,0)) then
					xJokenUpdF = 1			
				end if
			next
		case SQL_NG
			call csOutputLogTxt(err.number, "afUpdKosinbi(crwcommon.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf020")
			call asDisplayMsg(99)
			exit function
		end select
	case SQL_NG
		call csOutputLogTxt(err.number, "afUpdKosinbi(crwcommon.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf020")
		call asDisplayMsg(99)
		exit function
	end select
	
  '*品質情報･栄養情報が前回と更新されているかチェック
	xSql = afSelectSQL(3,"M_FDB商品情報_商品基本他")
	xResult = cfMkArraySearchData(xSql,xTemp,xDataBefore,false)
	select case xResult
	case SQL_SUCCESS
		xSql = afSelectSQL(3,"WM_FDB商品情報_商品基本他")
		xSql = xSql & " AND SESSIONID='" & Session.SessionID & "'"
		xSql = xSql & " AND 作成日時='" & agstrWkTime & "'"
		xResult = cfMkArraySearchData(xSql,xTemp,xDataAfter,false)
		select case xResult
		case SQL_SUCCESS
			for xIdx = 0 to ubound(xDataAfter,1)
				if isNull(xDataBefore(xIdx,0)) then xDataBefore(xIdx,0)=""
				if isNull(xDataAfter(xIdx,0)) then xDataAfter(xIdx,0)=""
				if cstr(xDataBefore(xIdx,0))<>cstr(xDataAfter(xIdx,0)) then
					xJokenUpdF = 1			
				end if
			next
		case SQL_NG
			call csOutputLogTxt(err.number, "afUpdKosinbi(crwcommon.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf020")
			call asDisplayMsg(99)
			exit function
		end select
	case SQL_NG
		call csOutputLogTxt(err.number, "afUpdKosinbi(crwcommon.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf020")
		call asDisplayMsg(99)
		exit function
	end select
	xSql = afSelectSQL(3,"M_FDB商品情報_品質一般")
	xResult = cfMkArraySearchData(xSql,xTemp,xDataBefore,false)
	select case xResult
	case SQL_SUCCESS
		xSql = afSelectSQL(3,"WM_FDB商品情報_品質一般")
		xSql = xSql & " AND SESSIONID='" & Session.SessionID & "'"
		xSql = xSql & " AND 作成日時='" & agstrWkTime & "'"
		xResult = cfMkArraySearchData(xSql,xTemp,xDataAfter,false)
		select case xResult
		case SQL_SUCCESS
			for xIdx = 0 to ubound(xDataAfter,1)
				if isNull(xDataBefore(xIdx,0)) then xDataBefore(xIdx,0)=""
				if isNull(xDataAfter(xIdx,0)) then xDataAfter(xIdx,0)=""
				if cstr(xDataBefore(xIdx,0))<>cstr(xDataAfter(xIdx,0)) then
					xJokenUpdF = 1			
				end if
			next
		case SQL_NG
			call csOutputLogTxt(err.number, "afUpdKosinbi(crwcommon.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf020")
			call asDisplayMsg(99)
			exit function
		end select
	case SQL_NG
		call csOutputLogTxt(err.number, "afUpdKosinbi(crwcommon.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf020")
		call asDisplayMsg(99)
		exit function
	end select
	xSql = afSelectSQL(3,"M_FDB商品情報_品質詳細")
	xResult = cfMkArraySearchData(xSql,xTemp,xDataBefore,false)
	select case xResult
	case SQL_SUCCESS
		xSql = afSelectSQL(3,"WM_FDB商品情報_品質詳細")
		xSql = xSql & " AND SESSIONID='" & Session.SessionID & "'"
		xSql = xSql & " AND 作成日時='" & agstrWkTime & "'"
		xResult = cfMkArraySearchData(xSql,xTemp,xDataAfter,false)
		select case xResult
		case SQL_SUCCESS
			for xIdx = 0 to ubound(xDataAfter,1)
				if isNull(xDataBefore(xIdx,0)) then xDataBefore(xIdx,0)=""
				if isNull(xDataAfter(xIdx,0)) then xDataAfter(xIdx,0)=""
				if cstr(xDataBefore(xIdx,0))<>cstr(xDataAfter(xIdx,0)) then
					xJokenUpdF = 1			
				end if
			next
		case SQL_NG
			call csOutputLogTxt(err.number, "afUpdKosinbi(crwcommon.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf020")
			call asDisplayMsg(99)
			exit function
		end select
	case SQL_NG
		call csOutputLogTxt(err.number, "afUpdKosinbi(crwcommon.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf020")
		call asDisplayMsg(99)
		exit function
	end select
	
  '*各更新日をUpdate
	if xKihonUpdF=1 then
		xSql = "UPDATE WM_FDB商品情報_商品基本他 SET 基本情報の更新日='" & format(Now(),"yyyy/mm/dd") & "' "
		xSql = xSql & "WHERE 業者CD=" & agstrGyosyaCd
		xSql = xSql & "AND メーカーコード='" & Request("wkMakerCd") & "' "
		xSql = xSql & "AND メーカープライベートコード='" & Request("wkMakerPrvCd") & "' "
		xSql = xSql & "AND 共通商品コード='" & Request("wkCmGoodsCd") & "' "	
		xSql = xSql & "AND SESSIONID='" & Session.SessionID & "' "
		xSql = xSql & "AND 作成日時='" & agstrWkTime & "'"
		call xDebugLog("crwcommon.asp","afUpdKosinbi",3,Trim(Request("wkMakerCd")),Trim(Request("wkMakerPrvCd")),Trim(Request("wkCmGoodsCd")),xSql) '★★★デバッグログ
		objConn.execute xSql
		if err<>0 then
			call csOutputLogTxt(err.number, "afUpdKosinbi(crwcommon.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf020")
			call asDisplayMsg(99)
			call xDebugLog("crwcommon.asp","afUpdKosinbi",2,Trim(Request("wkMakerCd")),Trim(Request("wkMakerPrvCd")),Trim(Request("wkCmGoodsCd")),xSql) '★★★デバッグログ
			exit function
		end if
	end if
	if xJokenUpdF=1 then
		xSql = "UPDATE WM_FDB商品情報_価格他 SET [納価・条件情報の更新日]='" & format(Now(),"yyyy/mm/dd") & "' "
		xSql = xSql & "WHERE 業者CD=" & agstrGyosyaCd
		xSql = xSql & "AND メーカーコード='" & Request("wkMakerCd") & "' "
		xSql = xSql & "AND メーカープライベートコード='" & Request("wkMakerPrvCd") & "' "
		xSql = xSql & "AND 共通商品コード='" & Request("wkCmGoodsCd") & "' "
		xSql = xSql & "AND SESSIONID='" & Session.SessionID & "' "
		xSql = xSql & "AND 作成日時='" & agstrWkTime & "'"
		call xDebugLog("crwcommon.asp","afUpdKosinbi",3,Trim(Request("wkMakerCd")),Trim(Request("wkMakerPrvCd")),Trim(Request("wkCmGoodsCd")),xSql) '★★★デバッグログ
		objConn.execute xSql
		if err<>0 then
			call csOutputLogTxt(err.number, "afUpdKosinbi(crwcommon.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf020")
			call asDisplayMsg(99)
			call xDebugLog("crwcommon.asp","afUpdKosinbi",3,Trim(Request("wkMakerCd")),Trim(Request("wkMakerPrvCd")),Trim(Request("wkCmGoodsCd")),xSql) '★★★デバッグログ
			exit function
		end if	
	end if
	if xEiyoUpdF=1 then
		xSql = "UPDATE WM_FDB商品情報_品質詳細 SET [品質系・栄養情報の更新日]='" & format(Now(),"yyyy/mm/dd") & "' "
		xSql = xSql & "WHERE 業者CD=" & agstrGyosyaCd
		xSql = xSql & "AND メーカーコード='" & Request("wkMakerCd") & "' "
		xSql = xSql & "AND メーカープライベートコード='" & Request("wkMakerPrvCd") & "' "
		xSql = xSql & "AND 共通商品コード='" & Request("wkCmGoodsCd") & "' "
		xSql = xSql & "AND SESSIONID='" & Session.SessionID & "' "
		xSql = xSql & "AND 作成日時='" & agstrWkTime & "'"
		call xDebugLog("crwcommon.asp","afUpdKosinbi",3,Trim(Request("wkMakerCd")),Trim(Request("wkMakerPrvCd")),Trim(Request("wkCmGoodsCd")),xSql) '★★★デバッグログ
		objConn.execute xSql
		if err<>0 then
			call csOutputLogTxt(err.number, "afUpdKosinbi(crwcommon.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf020")
			call asDisplayMsg(99)
			call xDebugLog("crwcommon.asp","afUpdKosinbi",2,Trim(Request("wkMakerCd")),Trim(Request("wkMakerPrvCd")),Trim(Request("wkCmGoodsCd")),xSql) '★★★デバッグログ
			exit function
		end if	
	end if
	
	afUpdKosinbi = true

End Function
%>

<%
Function afSelectSQL(apKosin, apTable)
'************************************************************************
'*  関数名　　: afSelectSQL()
'*  版数　　　: 001
'*  機能概要　: select文の項目名を返す
'*  引数　　　: apKosin:該当更新項目 apTable:ﾃｰﾌﾞﾙ名
'*  戻り値　　: SQL
'*  備考　　　:
'*  更新履歴　: 2008/11/20  新規作成  by 土井
'*			  : 2010/06/29 Rev 10.6.29 食の安心改善対応（一時保存、複写機能他） by M.Iiduka
'************************************************************************
Dim xSql

	xSql = ""
	
	select case apKosin
	case 1
		'基本情報の更新日
		select case apTable
		case "M_FDB商品情報_商品基本他", "WM_FDB商品情報_商品基本他"
			xSql = "SELECT メーカーコード区分,メーカーコード,メーカープライベートコード,共通商品コード,情報提供者ＧＬＮ,情報受領者ＧＬＮ,[メーカーコード（代表メーカーコード）],ＧＴＩＮ,次下位層ＧＴＩＮ,次下位層アイテム数,最下位層ＧＴＩＮ,以前のＧＴＩＮ,"
			xSql = xSql & "[ＪＩＣＦＳコード（標準分類）],[GPC（グローバル商品分類コード）],同一JAN存在数,商品コード種別,ソースマーキングの有無,[標準・短縮識別区分],[単品（個装）・集合包装識別区分],内訳レコードの有無区分,内訳レコード登録完了フラグ,商品種別識別区分,"
			xSql = xSql & "[単品（個装）入数],内容量,内容量単位コード,[容器形態コード（内容物容器形態）],[容器形態コード（外装容器形態）],[商品サイズ＜幅＞],[商品サイズ＜高さ＞],[商品サイズ＜奥行＞],商品サイズ単位,総重量,総重量単位コード,固形量,固形量単位コード,"
			xSql = xSql & "容積,[商品特徴（フル）],[商品特徴（概要）],[商品特徴（短）],輸入国産区分,登録内容区分,関連商品区分,関連商品共通商品コード,関連商品プライベートコード,[PB/NB分類コード],販売エリア,販売チャンネル,内訳商品数,[内包商品コード（プライベートコード）],"
			xSql = xSql & "[内包商品コード（共通商品コード）],[メーカー出荷単位（商品情報）],店頭販売単位フラグ,物流単位フラグ,決済単位フラグ,販売対象国コード,販売対象地域コード,[定貫/不定貫フラグ],ＣＦ投入量,[取り扱い注意（危険物等）区分],メーカー発売日,メーカー終売日,"
			xSql = xSql & "削除日付,情報公開可能年月日,[メーカー名（正式メーカー名）],[メーカー名（正式メーカーカナ名）],[商品名－短縮メーカー名],[商品カナ名－短縮メーカー名],メーカー正式商品名,[メーカー正式商品名（カナ）],[商品名（漢字）],[商品名・長],[商品名・短],"
			xSql = xSql & "[商品カナ名・長],[商品カナ名・短],レシート名,[ブランド名（漢字）],[ブランド名（カナ）],[サブブランド名（漢字）],商品グループ,変更内容,[IF/DB登録許可区分] "
		case "M_FDB商品情報_価格他","WM_FDB商品情報_価格他"	
			xSql = "SELECT ユニット容量,ユニット単位コード,消費税区分,消費税率,[tax agency code],メーカー希望小売価格区分,メーカー希望小売価格本体総額区分,メーカー希望小売価格,新価格,希望小売価格切替日付,新価格適用日,空容器保証金単価,空容器保証金単価切替日,仕切価格,"
			xSql = xSql & "二次卸価格,三次卸価格,倉入れ条件,二次直送条件,三次直送条件,小売直送条件,条件単位,[納価・条件情報の更新日],酒類識別区分,酒類分類,単品容量,アルコール分,ワインカラー,ワイン原産地,ワイン分類,エキス分,製法品質表示コード,製法品質内訳コード,"
			xSql = xSql & "日本酒度,酸度,都道府県コード,酒類味分類,清酒麹米名,清酒麹米歩合,清酒掛米名,清酒掛米歩合,清酒濃淡度区分,洋酒分類,調理方法有無区分,揚げる,電子レンジ,フライパン,コンベクションオーブン,湯煎,蒸す,煮る,オーブントースター,自然解凍,流水解凍,冷蔵庫解凍,希釈 "
		case "M_FDB商品情報_表示1","WM_FDB商品情報_表示1"
			xSql = "SELECT 原産国コード,原産国 "
		end select
	
	case 2
		'納価･条件情報の更新日
		select case apTable
		case "M_FDB商品情報_価格他","WM_FDB商品情報_価格他"	
			xSql = "SELECT 仕切価格,二次卸価格,三次卸価格,倉入れ条件,二次直送条件,三次直送条件,小売直送条件,条件単位 "
		end select
		
	case 3
		'品質系情報･栄養情報の更新日
		select case apTable
		case "M_FDB商品情報_商品基本他", "WM_FDB商品情報_商品基本他"
			xSql = "SELECT 保存時温度帯区分,[保存時最高温度（℃）（メーカー）],[保存時最低温度（℃）（メーカー）],[賞味・消費区分],品質保証期間値,品質保証期間単位コード "
		case "M_FDB商品情報_品質一般", "WM_FDB商品情報_品質一般"
			xSql = "SELECT 業界カテゴリ分類,原型バラ単位の重量規定,原型バラ重量,[原型バラサイズ＜幅＞],[原型バラサイズ＜高さ＞],[原型バラサイズ＜奥行＞],原型バラの単品当たり入数目安,[召し上がり方・利用方法],製造者名,製造者住所,製造者電話番号,"
			xSql = xSql & "販売者名,販売者住所,販売者電話番号,輸入者名,輸入者住所,輸入者電話番号,加工者名,加工者住所,消費者問い合わせ先,品質情報作成承認日,品質保持剤の有無,[有機・特定栽培表示],[警告・ＰＬ対応表示],病者用食品,"
			xSql = xSql & "[妊産婦、授乳婦用調製粉乳],乳幼児用調製粉乳,[えん下困難者用食品（高齢者用食品）],特定保健用食品,栄養機能食品,特別用途食品等の商品コメント "
		case "M_FDB商品情報_品質詳細", "WM_FDB商品情報_品質詳細"
			xSql = "SELECT 製造者のＰＬ保険加入内容,製造工場のアレルゲンコンタミ注意喚起,販売者のＰＬ保険加入内容,[原材料（個別）],[原材料（個別）の配合比率],自社検査室の有無 "
		case "M_FDB商品情報_アレルゲン他", "WM_FDB商品情報_アレルゲン他"

		case "M_FDB商品情報_計算用栄養成分", "WM_FDB商品情報_計算用栄養成分"

		case "M_FDB商品情報_表示用栄養成分", "WM_FDB商品情報_表示用栄養成分"

		case "M_FDB商品情報_表示1", "WM_FDB商品情報_表示1"

		case "M_FDB商品情報_表示2", "WM_FDB商品情報_表示2"

		end select
		
	end select
	
	if agblTblFlg=1 and left(apTable,1)<>"W" then
		xSql = xSql & "FROM " & apTable & "_企業 "
		xSql = xSql & "WHERE 企業CD=" & agstrGyosyaCd
	else
		xSql = xSql & "FROM " & apTable & " "
		xSql = xSql & "WHERE 業者CD=" & agstrGyosyaCd
	end if
	xSql = xSql & "AND メーカーコード='" & Request("wkMakerCd") & "' "
	xSql = xSql & "AND メーカープライベートコード='" & Request("wkMakerPrvCd") & "' "
	xSql = xSql & "AND 共通商品コード='" & Request("wkCmGoodsCd") & "'"
		
	afSelectSQL = xSql

End Function
%>

<%
function asGetMakerCode()
'************************************************************************
'*  関数名　　: asGetMakerCode() 
'*  版数　　　: 001
'*  機能概要　: ﾒｰｶｰﾏｽﾀ情報取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/04/09  新規作成  by 土井
'************************************************************************
Dim xSql
Dim xTemp
Dim xBuff()

	asGetMakerCode = false

	xSql = "SELECT ﾒｰｶｰｺｰﾄﾞ区分, ﾒｰｶｰCD, ﾒｰｶｰ名称, ﾒｰｶｰｶﾅ名称, ﾒｰｶｰ略称, ﾒｰｶｰ略称ｶﾅ名称 "
	xSql = xSql & "FROM M_ﾒｰｶｰ WHERE ASPITﾒｰｶｰCD=" & agAspitMakerCD
	select case cfMkArraySearchData(xSql,xTemp,xBuff,false)
	case SQL_NG
		call csOutputLogTxt(err.number, "asGetMakerCode(crwcommon.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf020")
		call asDisplayMsg(99)
		exit function
	case SQL_DATA_NONE
		call asDisplayMsg(20)
		exit function	
	case SQL_SUCCESS
		agstrGyosyaCD = 0
		agstrMakerCDkbn = xBuff(0,0)
		agstrMakerCD = xBuff(1,0)
		agstrMakerNM = xBuff(2,0)			
		agstrMakerNMKana = xBuff(3,0)
		agstrMakerNMRyaku = xBuff(4,0)
		agstrMakerNMRyakuKana = xBuff(5,0)
	end select
		
	asGetMakerCode = true

end function
%>

<%
Function asSetHikoukai(ByVal Renban)
'************************************************************************
'*  関数名　　: asSetHikoukai() 
'*  版数　　　: 001
'*  機能概要　: 非公開設定項目を取得(店舗ﾛｸﾞｲﾝ時のみ)
'*  引数　　　: Renban:項目連番
'*  戻り値　　: 0:NOT非公開項目 / 1:非公開項目 / 2:品質、価格非公開項目
'*  備考　　　:
'*  更新履歴　: 2009/11/04 Rev 9.11.4 新規作成  by 橋本
'*			  : 2010/06/29 Rev 10.6.29 食の安心改善対応（一時保存、複写機能他） by M.Iiduka
'************************************************************************
	Dim xSql
	Dim xCount
	Dim xTempArr()

	if cstr(Request("hidflgSecretHin")) = "1" or cstr(Request("hidflgSecretKak")) = "1" then
		xSql = xSql & "SELECT 項目連番 FROM (SELECT * FROM M_FDBﾏｽﾀ項目名管理 UNION ALL SELECT * FROM M_FDBﾏｽﾀ項目名管理_特定ﾕｰｻﾞ専用) AS M_FDBﾏｽﾀ項目名管理 "
		xSql = xSql & "WHERE "
		xSql = xSql & " 項目連番 = " & Renban
		xSql = xSql & " AND ﾏｽﾀ識別CD = " & agMastCtgryId
		if Request("hidflgSecretHin") = 1 then
			if Request("hidflgSecretKak") = 1 then
				xSql = xSql & " AND (品質公開項目 = 1 "
			else
				xSql = xSql & " AND 品質公開項目 = 1 "
			end if
		end if
		
		if Request("hidflgSecretHin") = 1 then
			if Request("hidflgSecretKak") = 1 then
				xSql = xSql & " OR 価格公開項目 = 1) "
			end if
		else
			xSql = xSql & " AND 価格公開項目 = 1 "
		end if
	
		select case cfMkArraySearchData(xSql,xCount,xTempArr,false)
			case SQL_NG
				call csOutputLogTxt(err.number, "asSetHikoukai(crwcommon.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf020")
			case SQL_DATA_NONE
				'品質/価格非公開項目でない場合
				asSetHikoukai = 0
			case SQL_SUCCESS
				asSetHikoukai = 2
		end select
	end if
	
	if cstr(SESSION("wk_ComType")) = cstr(CON_TENPO) then
		'M_FDB商品情報条件設定_非公開項目を取得
		xSql = "SELECT 項目連番 "
		xSql = xSql & " FROM"
		xSql = xSql & " M_FDB商品情報条件設定_非公開項目" 
		xSql = xSql & " WHERE"
		xSql = xSql & " 企業CD = " & SESSION("Wk_ComCD")
		xSql = xSql & " AND 項目連番 = " & Renban
		xSql = xSql & " AND ﾏｽﾀ識別CD = " & agMastCtgryId
		xSql = xSql & " AND (FC区分 = 9 "
		xSql = xSql & "		OR FC区分 ="
		xSql = xSql & "		(SELECT"
		xSql = xSql & "		 真FC区分 FROM M_店舗"
		xSql = xSql & "		WHERE"
		xSql = xSql & "		企業CD = " & SESSION("Wk_ComCd")
		xSql = xSql & "		 AND"
		xSql = xSql & "		店舗CD = " & SESSION("Wk_BrcCd")
		xSql = xSql & "		))"
		xSql = xSql & " AND (isnull([PB/NB分類コード],'') = ''"
		xSql = xSql & "		 OR [PB/NB分類コード] = '9' "
		if CStr(agPbNbCD) <> "" then
			xSql = xSql & "	OR [PB/NB分類コード] = " & agPbNbCD
		end if
		xSql = xSql & "		)"

		select case cfMkArraySearchData(xSql,xCount,xTempArr,false)
			case SQL_NG
				call csOutputLogTxt(err.number, "asSetHikoukai(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf020")
			case SQL_DATA_NONE
				'非公開項目でない場合(品質・価格非公開でない場合に限る)
				if asSetHikoukai <> 2 then
					asSetHikoukai = 0
				end if
			case SQL_SUCCESS
				asSetHikoukai = 1
		end select
	end if
		   
end Function
%>

<%
Function asSetHissuKoumoku()
'************************************************************************
'*  関数名　　: asSetHissuKoumoku() 
'*  版数　　　: 001
'*  機能概要　: 必須項目取得
'*  引数　　　: Renban:項目連番
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/11/04 Rev 9.11.4 新規作成  by 橋本
'************************************************************************
	Dim xSql
	Dim xIdx

	'M_FDB商品情報条件設定_必須項目を取得
	xSql = "SELECT 項目連番"
	xSql = xSql & " FROM M_FDB商品情報条件設定_必須項目"
	xSql = xSql & " WHERE ﾏｽﾀ識別CD = " & agMastCtgryId
	
	if CStr(agAspitMakerCD) = "0" then
	'メーカー以外
	
		xSql = xSql & " AND 企業CD = " & SESSION("wk_ComCd")
			   
		'店舗ログイン時は企業区分「3」とする
		if cstr(SESSION("wk_ComType")) = cstr(CON_TENPO) then
			xSql = xSql & " AND 企業区分 = 3"
		else
			xSql = xSql & " AND 企業区分 = " & SESSION("wk_ComType")
		end if
		
	else
	'メーカーorメーカー成りすまし
		xSql = xSql & " AND 企業CD = " & agAspitMakerCD
		xSql = xSql & " AND 企業区分 = 6"
	end if
	
	select case cfMkArraySearchData(xSql,agHissDataCnt,agstrHissData,false)
		case SQL_NG
			call csOutputLogTxt(err.number, "asSetHissuKoumoku(crwcommon.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf020")
			asSetHissuKoumoku = false
		case SQL_DATA_NONE
			ReDim agHissuKoumoku(-1)
			asSetHissuKoumoku = true
		case SQL_SUCCESS
		ReDim agHissuKoumoku(ubound(agstrHissData,2))
		for xIdx=0 to ubound(agstrHissData,2)
			agHissuKoumoku(xIdx) = agstrHissData(0,xIdx)
			asSetHissuKoumoku = true
		next
	end select
	
end Function
%>

<%
Function afInsertRireki()
'************************************************************************
'*  関数名　　: afInsertRireki() 
'*  版数　　　: 001
'*  機能概要　: 履歴テーブルへInsert
'*  引数　　　: なし
'*  戻り値　　: なし
'*  備考　　　:
'*  更新履歴　: 2009/11/04 Rev 9.11.4 新規作成  by 橋本
'*          　: 2010/01/18 Rev 10.1.18 外食全企業登録対応  by 池松
'************************************************************************
	Dim xIdx
    Dim xIdxColumun
	Dim xSql
    Dim xSqlColumunDetail
    Dim xSqlColumunDetail_Select
    Dim xSqlDiff
	Dim xCount
	Dim xTempArr()
    Dim xstrTableNameMaster
    Dim xstrTableNameRireki
    Dim xstrTableNameWork

	afInsertRireki = false
	
	'履歴保持件数取得
	if afGetRirekiMAX() then
	
		on error resume next
		
		for xIdx=0 to 16
            if xIdx <> 15 And xIdx <> 14 And xIdx <> 13 And xIdx <> 12 And xIdx <> 11 And xIdx <> 10 And xIdx <> 8 Then
                '画像（12）については、保存時に項目を絞ること、また履歴保存条件も異なることから別途実施
                'ITF（10）、内訳（11）については、履歴保存条件が異なることから別途実施
			    if agblTblFlg=1 then
				    xSql = "SELECT * FROM " & agTableName(xIdx) & "_企業 "
				    xSql = xSql & " WHERE 企業CD=" & agstrGyosyaCd
			    else
				    xSql = "SELECT * FROM " & agTableName(xIdx)
				    xSql = xSql & " WHERE 業者CD=" & agstrGyosyaCd
			    end if
			    xSql = xSql & " AND メーカーコード='" & Request("wkMakerCd") & "'"
			    xSql = xSql & " AND メーカープライベートコード='" & Request("wkMakerPrvCd") & "'"
			    xSql = xSql & " AND 共通商品コード='" & Request("wkCmGoodsCd") & "'"
			    select case cfMkArraySearchData(xSql,xCount,xTempArr,false)
			    case SQL_SUCCESS	
				    if agblTblFlg=1 then
					    xSql = "INSERT INTO " & agRirekiTableName(xIdx) & "_企業 "
					    xSql = xSql & " SELECT '" & agstrWkTime & "',  * FROM " & agTableName(xIdx) & "_企業 "
					    xSql = xSql & " WHERE 企業CD=" & agstrGyosyaCd
				    else
					    xSql = "INSERT INTO " & agRirekiTableName(xIdx)
					    xSql = xSql & " SELECT '" & agstrWkTime & "',  * FROM " & agTableName(xIdx)
					    xSql = xSql & " WHERE 業者CD=" & agstrGyosyaCd
				    end if
				    xSql = xSql & " AND メーカーコード='" & Request("wkMakerCd") & "'"
				    xSql = xSql & " AND メーカープライベートコード='" & Request("wkMakerPrvCd") & "'"
				    xSql = xSql & " AND 共通商品コード='" & Request("wkCmGoodsCd") & "'"
				    call xDebugLog("crwcommon.asp","afInsertRireki",3,Request("wkMakerCd"),Request("wkMakerPrvCd"),Request("wkCmGoodsCd"),xSql) '★★★デバッグログ
				    objConn.execute xSql
				    if err<>0 then
					    objConn.RollbackTrans
					    call csOutputLogTxt(err.number, "asInsertRireki(crwcommon.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf020")
					    call xDebugLog("crwcommon.asp","afInsertRireki",2,Request("wkMakerCd"),Request("wkMakerPrvCd"),Request("wkCmGoodsCd"),xSql) '★★★デバッグログ
				        exit function
				    end if
				    'L_ﾛｸﾞに登録
				    call csInsLog(0,xSql,1,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
			    end select
            end if
		next

        '（8）M_履歴_FDB商品情報_品質詳細（画像のG09,G10の内容が入るため、個別実施）
		if agblTblFlg=1 then
            xstrTableNameMaster = agTableName(8) & "_企業"
            xstrTableNameRireki = agRirekiTableName(8) & "_企業"
        else
            xstrTableNameMaster = agTableName(8)
            xstrTableNameRireki = agRirekiTableName(8)
        end if		
        xstrTableNameWork = "W" & agTableName(8)

		xSql = "SELECT * FROM " & xstrTableNameMaster
		if agblTblFlg=1 then
			xSql = xSql & " WHERE 企業CD=" & agstrGyosyaCd
		else
			xSql = xSql & " WHERE 業者CD=" & agstrGyosyaCd
		end if
		xSql = xSql & " AND メーカーコード='" & Request("wkMakerCd") & "'"
		xSql = xSql & " AND メーカープライベートコード='" & Request("wkMakerPrvCd") & "'"
		xSql = xSql & " AND 共通商品コード='" & Request("wkCmGoodsCd") & "'"
		select case cfMkArraySearchData(xSql,xCount,xTempArr,false)
		case SQL_SUCCESS	

			if agblTblFlg=1 then
                xSqlColumunDetail = xSqlColumunDetail & agstrColumunNameDetail(0)
            else
                xSqlColumunDetail = xSqlColumunDetail & agstrColumunNameDetail(1)
            end if
            for xIdxColumun = 2 to 17
                if xIdxColumun <> 11 And xIdxColumun <> 12 And xIdxColumun <> 14 And xIdxColumun <> 15 then
                    '「製造工程図」「品質規格と管理基準」項目はINSERT対象外（ともに画像）
                    xSqlColumunDetail = xSqlColumunDetail & "," & agstrColumunNameDetail(xIdxColumun)
                end if
            next

			xSql = "INSERT INTO " & xstrTableNameRireki
            xSql = xSql & "([変更日付], " & xSqlColumunDetail & ")"
			xSql = xSql & " SELECT '" & agstrWkTime & "', " & xSqlColumunDetail & " FROM " & xstrTableNameMaster
			if agblTblFlg=1 then
				xSql = xSql & " WHERE 企業CD=" & agstrGyosyaCd
			else
				xSql = xSql & " WHERE 業者CD=" & agstrGyosyaCd
			end if
			xSql = xSql & " AND メーカーコード='" & Request("wkMakerCd") & "'"
			xSql = xSql & " AND メーカープライベートコード='" & Request("wkMakerPrvCd") & "'"
			xSql = xSql & " AND 共通商品コード='" & Request("wkCmGoodsCd") & "'"

			call xDebugLog("crwcommon.asp","afInsertRireki",3,Request("wkMakerCd"),Request("wkMakerPrvCd"),Request("wkCmGoodsCd"),xSql) '★★★デバッグログ
			objConn.execute xSql
			if err<>0 then
				objConn.RollbackTrans
				call csOutputLogTxt(err.number, "asInsertRireki(crwcommon.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf020")
				call xDebugLog("crwcommon.asp","afInsertRireki",2,Request("wkMakerCd"),Request("wkMakerPrvCd"),Request("wkCmGoodsCd"),xSql) '★★★デバッグログ
				exit function
			end if
			'L_ﾛｸﾞに登録
			call csInsLog(0,xSql,1,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
		end select

        '（13）M_履歴_FDBASPIT使用期間（画像のG99の内容が入るため、個別実施）
		if agblTblFlg=1 then
            xstrTableNameMaster = agTableName(13) & "_企業"
            xstrTableNameRireki = agRirekiTableName(13) & "_企業"
        else
            xstrTableNameMaster = agTableName(13)
            xstrTableNameRireki = agRirekiTableName(13)
        end if		
        xstrTableNameWork = "W" & agTableName(13)

		xSql = "SELECT * FROM " & xstrTableNameMaster
		if agblTblFlg=1 then
			xSql = xSql & " WHERE 企業CD=" & agstrGyosyaCd
		else
			xSql = xSql & " WHERE 業者CD=" & agstrGyosyaCd
		end if
		xSql = xSql & " AND メーカーコード='" & Request("wkMakerCd") & "'"
		xSql = xSql & " AND メーカープライベートコード='" & Request("wkMakerPrvCd") & "'"
		xSql = xSql & " AND 共通商品コード='" & Request("wkCmGoodsCd") & "'"
		select case cfMkArraySearchData(xSql,xCount,xTempArr,false)
		case SQL_SUCCESS	

            '「備考」の項目比較がいるので、一意の書き方では逆に見にくい。よって個別にSQL組み立てる。
			xSql = "INSERT INTO " & xstrTableNameRireki
            xSql = xSql & "( [変更日付]"
    		if agblTblFlg=1 then
    			xSql = xSql & ", [企業CD]"
            else
	    		xSql = xSql & ", [業者CD]"
            end if
			xSql = xSql & ", [メーカーコード]"
			xSql = xSql & ", [メーカープライベートコード]"
			xSql = xSql & ", [共通商品コード]"
			xSql = xSql & ", [ASPIT使用開始日]"
			xSql = xSql & ", [ASPIT使用終了日]"
			xSql = xSql & ", [添付ファイル備考]"
            '添付ファイルは保存しない（サイズ削減）
			xSql = xSql & ", [添付ファイル_拡張子]"
			xSql = xSql & ", [ﾕｰｻﾞID]"
			xSql = xSql & ", [更新日付])"
			xSql = xSql & " SELECT " 
            xSql = xSql & "'" & agstrWkTime & "' " 
    		if agblTblFlg=1 then
			    xSql = xSql & ", TBL_MASTER.[企業CD]"
            else
    			xSql = xSql & ", TBL_MASTER.[業者CD]"
            end if
			xSql = xSql & ", TBL_MASTER.[メーカーコード]"
			xSql = xSql & ", TBL_MASTER.[メーカープライベートコード]"
			xSql = xSql & ", TBL_MASTER.[共通商品コード]"
			xSql = xSql & ", TBL_MASTER.[ASPIT使用開始日]"
			xSql = xSql & ", TBL_MASTER.[ASPIT使用終了日]"
			xSql = xSql & ", TBL_MASTER.[添付ファイル備考]"
            '添付ファイルは保存しない（サイズ削減）
			xSql = xSql & ", CASE WHEN TBL_MASTER.[添付ファイル備考] <> TBL_WORK.[添付ファイル備考] THEN TBL_MASTER.[添付ファイル_拡張子]"
			xSql = xSql & "       ELSE '' END AS [添付ファイル_拡張子]"  '拡張子は「備考」が変更があった場合のみ保存
			xSql = xSql & ", TBL_MASTER.[ﾕｰｻﾞID]"
			xSql = xSql & ", TBL_MASTER.[更新日付]"
            xSql = xSql & " FROM " & xstrTableNameMaster & " TBL_MASTER "
            xSql = xSql & " LEFT JOIN " & xstrTableNameWork & " TBL_WORK "
			if agblTblFlg=1 then
                xSql = xSql & "  ON  TBL_MASTER.企業CD = TBL_WORK.業者CD "
			else
                xSql = xSql & "  ON  TBL_MASTER.業者CD = TBL_WORK.業者CD "
			end if
            xSql = xSql & "  AND TBL_MASTER.メーカーコード = TBL_WORK.メーカーコード "
            xSql = xSql & "  AND TBL_MASTER.メーカープライベートコード = TBL_WORK.メーカープライベートコード "
            xSql = xSql & "  AND TBL_MASTER.共通商品コード = TBL_WORK.共通商品コード "
		    xSql = xSql & "  AND TBL_WORK.SESSIONID='" & Session.SessionID & "' "
		    xSql = xSql & "  AND TBL_WORK.作成日時='" & agstrWkTime & "'"
			if agblTblFlg=1 then
				xSql = xSql & " WHERE TBL_MASTER.企業CD=" & agstrGyosyaCd
			else
				xSql = xSql & " WHERE TBL_MASTER.業者CD=" & agstrGyosyaCd
			end if
			xSql = xSql & " AND TBL_MASTER.メーカーコード='" & Request("wkMakerCd") & "'"
			xSql = xSql & " AND TBL_MASTER.メーカープライベートコード='" & Request("wkMakerPrvCd") & "'"
			xSql = xSql & " AND TBL_MASTER.共通商品コード='" & Request("wkCmGoodsCd") & "'"

			call xDebugLog("crwcommon.asp","afInsertRireki",3,Request("wkMakerCd"),Request("wkMakerPrvCd"),Request("wkCmGoodsCd"),xSql) '★★★デバッグログ
			objConn.execute xSql
			if err<>0 then
				objConn.RollbackTrans
				call csOutputLogTxt(err.number, "asInsertRireki(crwcommon.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf020")
				call xDebugLog("crwcommon.asp","afInsertRireki",2,Request("wkMakerCd"),Request("wkMakerPrvCd"),Request("wkCmGoodsCd"),xSql) '★★★デバッグログ
				exit function
			end if
			'L_ﾛｸﾞに登録
			call csInsLog(0,xSql,1,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
		end select


        'ﾒｰｶｰ登録商品、公開商品設定
		if cstr(SESSION("wk_ComType")) = CON_MAKERKBN or agKanrenUserID<>"" then
			xSql = "INSERT INTO "  & agRirekiTableName(14)
			xSql = xSql & " SELECT '" & agstrWkTime & "',  * FROM " & agTableName(14)
			xSql = xSql & " WHERE ASPITﾒｰｶｰCD=" & agAspitMakerCD
			xSql = xSql & " AND メーカーコード='" & Request("wkMakerCd") & "'"
			xSql = xSql & " AND メーカープライベートコード='" & Request("wkMakerPrvCd") & "'"
			xSql = xSql & " AND 共通商品コード='" & Request("wkCmGoodsCd") & "'"
			call xDebugLog("crwcommon.asp","afInsertRireki",3,Request("wkMakerCd"),Request("wkMakerPrvCd"),Request("wkCmGoodsCd"),xSql) '★★★デバッグログ
			objConn.execute xSql
			if err<>0 then
				objConn.RollbackTrans
				call csOutputLogTxt(err.number, "asInsertRireki(crwcommon.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf020")
				call xDebugLog("crwcommon.asp","afInsertRireki",2,Request("wkMakerCd"),Request("wkMakerPrvCd"),Request("wkCmGoodsCd"),xSql) '★★★デバッグログ
			exit function
			end if
			'L_ﾛｸﾞに登録
			call csInsLog(0,xSql,1,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
			
			xSql = "INSERT INTO "  & agRirekiTableName(15)
			xSql = xSql & " SELECT '" & agstrWkTime & "',  * FROM " & agTableName(15)
			if cstr(SESSION("wk_ComType")) = CON_MAKERKBN then
				xSql = xSql & " WHERE 業者CD=0 AND 企業CD=0 " 'メーカーのときは企業全体設定のみ削除
			else
				xSql = xSql & " WHERE 業者CD=0 " '業者のときは企業設定を全部削除
			end if
			xSql = xSql & " AND メーカーコード='" & Request("wkMakerCd") & "'"
			xSql = xSql & " AND メーカープライベートコード='" & Request("wkMakerPrvCd") & "'"
			xSql = xSql & " AND 共通商品コード='" & Request("wkCmGoodsCd") & "'"
			call xDebugLog("crwcommon.asp","afInsertRireki",3,Request("wkMakerCd"),Request("wkMakerPrvCd"),Request("wkCmGoodsCd"),xSql) '★★★デバッグログ
			objConn.execute xSql
			if err<>0 then
				objConn.RollbackTrans
				call csOutputLogTxt(err.number, "asInsertRireki(crwcommon.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf020")
				call xDebugLog("crwcommon.asp","afInsertRireki",2,Request("wkMakerCd"),Request("wkMakerPrvCd"),Request("wkCmGoodsCd"),xSql) '★★★デバッグログ
			exit function
			end if
			'L_ﾛｸﾞに登録
			call csInsLog(0,xSql,1,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
			
		end if
	
		afInsertRireki = true
	end if
	
End Function
%>

<%
Function afInsertRireki_Must()
'************************************************************************
'*  関数名　　: afInsertRireki_Must() 
'*  機能概要　: 履歴テーブルへInsert（事前チェック無しの直接INSERT用）
'*  引数　　　: なし
'*  戻り値　　: なし
'*  備考　　　: １商品に対して複数のレコード（画像ならG01,G02など）がある場合は
'*            : 事前チェックでは削除時にデータを拾いきれないため、直接実施
'*  更新履歴　: 2016/06/13 16_019 FDB画像削除対応（に伴う既存バグ修正） by 八太
'************************************************************************
	Dim xIdx
    Dim xIdxColumun
	Dim xSql
    Dim xSqlColumunGazou
    Dim xSqlDiff
	Dim xCount
	Dim xTempArr()
    Dim xstrTableNameMaster
    Dim xstrTableNameRireki
    Dim xstrTableNameWork

	afInsertRireki_Must = false

	'履歴保持件数取得
	if afGetRirekiMAX() then
	
		on error resume next

        '履歴（ITF、内訳）の作成：テーブル配列番号「ITF：10、内訳：11」
		for xIdx = 10 to 11
		    if agblTblFlg=1 then
                xstrTableNameMaster = agTableName(xIdx) & "_企業"
                xstrTableNameRireki = agRirekiTableName(xIdx) & "_企業"
            else
                xstrTableNameMaster = agTableName(xIdx)
                xstrTableNameRireki = agRirekiTableName(xIdx)
            end if		
            xstrTableNameWork = "W" & agTableName(xIdx)

		    xSql = "SELECT * FROM " & xstrTableNameMaster
            if agblTblFlg=1 then
			    xSql = xSql & " WHERE 企業CD=" & agstrGyosyaCd
		    else
			    xSql = xSql & " WHERE 業者CD=" & agstrGyosyaCd
		    end if
		    xSql = xSql & " AND メーカーコード='" & Request("wkMakerCd") & "'"
		    xSql = xSql & " AND メーカープライベートコード='" & Request("wkMakerPrvCd") & "'"
		    xSql = xSql & " AND 共通商品コード='" & Request("wkCmGoodsCd") & "'"
		    select case cfMkArraySearchData(xSql,xCount,xTempArr,false)
                case SQL_SUCCESS	

				    xSql = "INSERT INTO " & xstrTableNameRireki
				    xSql = xSql & " SELECT '" & agstrWkTime & "', * FROM " & xstrTableNameMaster
			        if agblTblFlg=1 then
				        xSql = xSql & " WHERE 企業CD=" & agstrGyosyaCd
			        else
				        xSql = xSql & " WHERE 業者CD=" & agstrGyosyaCd
			        end if
			        xSql = xSql & " AND メーカーコード='" & Request("wkMakerCd") & "'"
			        xSql = xSql & " AND メーカープライベートコード='" & Request("wkMakerPrvCd") & "'"
			        xSql = xSql & " AND 共通商品コード='" & Request("wkCmGoodsCd") & "'"

                    '履歴テーブルに保存するのは、変更があったものまたは削除（ITF番号や内訳個別に削除）されたもののみ
                    xSql = xSql & " AND "
                    xSql = xSql & " ( EXISTS (  "
                    xSql = xSql & "   SELECT * "
                    xSql = xSql & "   FROM " & xstrTableNameWork
                    xSql = xSql & "   WHERE "
                    xSql = xSql & "     " & xstrTableNameWork & ".SESSIONID = '" & Session.SessionID & "'"
			        if agblTblFlg=1 then
                        xSql = xSql & "     AND " & xstrTableNameWork & ".業者CD = " & xstrTableNameMaster & ".企業CD  "
                    else
                        xSql = xSql & "     AND " & xstrTableNameWork & ".業者CD = " & xstrTableNameMaster & ".業者CD  "
                    end if
                    xSql = xSql & "     AND " & xstrTableNameWork & ".メーカーコード = " & xstrTableNameMaster & ".メーカーコード  "
                    xSql = xSql & "     AND " & xstrTableNameWork & ".メーカープライベートコード = " & xstrTableNameMaster & ".メーカープライベートコード  "
                    xSql = xSql & "     AND " & xstrTableNameWork & ".共通商品コード = " & xstrTableNameMaster & ".共通商品コード  "

                    if xIdx = 10 Then
                        'ITF
                        xSql = xSql & "     AND " & xstrTableNameWork & ".ITFコード = " & xstrTableNameMaster & ".ITFコード "
                        xSql = xSql & "     AND ("
                        xSqlDiff = ""
                        for xIdxColumun = 7 to 93
                            'ＳＤＰコード ～ レコード連番 で、いずれかに変更があれば更新対象
                            if xSqlDiff <> "" then
                                xSqlDiff = xSqlDiff & " OR "
                            end if
                            xSqlDiff = xSqlDiff & " " & xstrTableNameWork & "." & agstrColumunNameITF(xIdxColumun) & " <> " & xstrTableNameMaster & "." & agstrColumunNameITF(xIdxColumun)
                        next 
                        xSql = xSql & xSqlDiff & ")"
                    else
                        '内訳
                        xSql = xSql & "     AND " & xstrTableNameWork & ".内訳商品のメーカープライベートコード = " & xstrTableNameMaster & ".内訳商品のメーカープライベートコード "
                        xSql = xSql & "     AND ("
                        xSqlDiff = ""
                        for xIdxColumun = 7 to 8
                            '内訳商品の共通商品コード ～ 個入数 で、いずれかに変更があれば更新対象
                            if xSqlDiff <> "" then
                                xSqlDiff = xSqlDiff & " OR "
                            end if
                            xSqlDiff = xSqlDiff & " " & xstrTableNameWork & "." & agstrColumunNameUchiwake(xIdxColumun) & " <> " & xstrTableNameMaster & "." & agstrColumunNameUchiwake(xIdxColumun)
                        next 
                        xSql = xSql & xSqlDiff & ")"
                    end if

                    xSql = xSql & " ) "
                    xSql = xSql & " OR "

                    xSql = xSql & " ( NOT EXISTS (  "
                    xSql = xSql & "   SELECT * "
                    xSql = xSql & "   FROM " & xstrTableNameWork
                    xSql = xSql & "   WHERE "
                    xSql = xSql & "     " & xstrTableNameWork & ".SESSIONID = '" & Session.SessionID & "'"
			        if agblTblFlg=1 then
                        xSql = xSql & "     AND " & xstrTableNameWork & ".業者CD = " & xstrTableNameMaster & ".企業CD  "
                    else
                        xSql = xSql & "     AND " & xstrTableNameWork & ".業者CD = " & xstrTableNameMaster & ".業者CD  "
                    end if
                    xSql = xSql & "     AND " & xstrTableNameWork & ".メーカーコード = " & xstrTableNameMaster & ".メーカーコード  "
                    xSql = xSql & "     AND " & xstrTableNameWork & ".メーカープライベートコード = " & xstrTableNameMaster & ".メーカープライベートコード  "
                    xSql = xSql & "     AND " & xstrTableNameWork & ".共通商品コード = " & xstrTableNameMaster & ".共通商品コード  "
                    if xIdx = 10 Then
                        'ITF
                        xSql = xSql & "     AND " & xstrTableNameWork & ".ITFコード = " & xstrTableNameMaster & ".ITFコード "
                    else
                        '内訳
                        xSql = xSql & "     AND " & xstrTableNameWork & ".内訳商品のメーカープライベートコード = " & xstrTableNameMaster & ".内訳商品のメーカープライベートコード "
                    end if
                    xSql = xSql & "     ) "
                    xSql = xSql & "   ) "
                    xSql = xSql & " ) "

			        call xDebugLog("crwcommon.asp","afInsertRireki_Must",3,Request("wkMakerCd"),Request("wkMakerPrvCd"),Request("wkCmGoodsCd"),xSql) '★★★デバッグログ
			        objConn.execute xSql
			        if err<>0 then
				        objConn.RollbackTrans
				        call csOutputLogTxt(err.number, "afInsertRireki_Must(crwcommon.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf020")
				        call xDebugLog("crwcommon.asp","afInsertRireki_Must",2,Request("wkMakerCd"),Request("wkMakerPrvCd"),Request("wkCmGoodsCd"),xSql) '★★★デバッグログ
			            exit function
			        end if
			        'L_ﾛｸﾞに登録
			        call csInsLog(0,xSql,1,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
		    end select
        next
    
        '履歴（画像）の作成：テーブル配列番号「12」
		if agblTblFlg=1 then
            xstrTableNameMaster = agTableName(12) & "_企業"
            xstrTableNameRireki = agRirekiTableName(12) & "_企業"
        else
            xstrTableNameMaster = agTableName(12)
            xstrTableNameRireki = agRirekiTableName(12)
        end if		
		xSql = "SELECT * FROM " & xstrTableNameMaster
        if agblTblFlg=1 then
			xSql = xSql & " WHERE 企業CD=" & agstrGyosyaCd
		else
			xSql = xSql & " WHERE 業者CD=" & agstrGyosyaCd
		end if
		xSql = xSql & " AND メーカーコード='" & Request("wkMakerCd") & "'"
		xSql = xSql & " AND メーカープライベートコード='" & Request("wkMakerPrvCd") & "'"
		xSql = xSql & " AND 共通商品コード='" & Request("wkCmGoodsCd") & "'"
		select case cfMkArraySearchData(xSql,xCount,xTempArr,false)
            case SQL_SUCCESS	

                '履歴テーブルにINSERTする項目の生成
                xSqlColumunGazou = ""
			    if agblTblFlg=1 then
                    xSqlColumunGazou = xSqlColumunGazou & agstrColumunNameGazou(0)
                else
                    xSqlColumunGazou = xSqlColumunGazou & agstrColumunNameGazou(1)
                end if
                for xIdxColumun = 2 to 33
                    if xIdxColumun <> 29 then
                    '「画像ファイル」項目はINSERT対象外
                        xSqlColumunGazou = xSqlColumunGazou & "," & agstrColumunNameGazou(xIdxColumun)
                    end if
                next

				xSql = "INSERT INTO " & xstrTableNameRireki
                xSql = xSql & "([変更日付], " & xSqlColumunGazou & ")"
				xSql = xSql & " SELECT '" & agstrWkTime & "', " & xSqlColumunGazou & " FROM " & xstrTableNameMaster
			    if agblTblFlg=1 then
				    xSql = xSql & " WHERE 企業CD=" & agstrGyosyaCd
			    else
				    xSql = xSql & " WHERE 業者CD=" & agstrGyosyaCd
			    end if
			    xSql = xSql & " AND メーカーコード='" & Request("wkMakerCd") & "'"
			    xSql = xSql & " AND メーカープライベートコード='" & Request("wkMakerPrvCd") & "'"
			    xSql = xSql & " AND 共通商品コード='" & Request("wkCmGoodsCd") & "'"

                '履歴テーブルに保存するのは、変更があったものまたは削除（G**単位）されたもののみ
                xSql = xSql & " AND  "
                '変更有りチェック（キーが同一で差分有無を確認）
                xSql = xSql & " ( EXISTS (  "
                xSql = xSql & "   SELECT * "
                xSql = xSql & "   FROM WM_FDB画像情報 "
                xSql = xSql & "   WHERE "
                xSql = xSql & "     WM_FDB画像情報.SESSIONID = '" & Session.SessionID & "'"
			    if agblTblFlg=1 then
                    xSql = xSql & "     AND WM_FDB画像情報.業者CD = " & xstrTableNameMaster & ".企業CD  "
                else
                    xSql = xSql & "     AND WM_FDB画像情報.業者CD = " & xstrTableNameMaster & ".業者CD  "
                end if
                xSql = xSql & "     AND WM_FDB画像情報.メーカーコード = " & xstrTableNameMaster & ".メーカーコード  "
                xSql = xSql & "     AND WM_FDB画像情報.メーカープライベートコード = " & xstrTableNameMaster & ".メーカープライベートコード  "
                xSql = xSql & "     AND WM_FDB画像情報.共通商品コード = " & xstrTableNameMaster & ".共通商品コード  "
                xSql = xSql & "     AND WM_FDB画像情報.画像区分 = " & xstrTableNameMaster & ".画像区分 "
                xSql = xSql & "     AND ("
                xSqlDiff = ""
                for xIdxColumun = 7 to 30
                    '棚割サイズ＜幅＞ ～ 拡張子 で、いずれかに変更があれば更新対象
                    if xSqlDiff <> "" then
                        xSqlDiff = xSqlDiff & " OR "
                    end if
                    xSqlDiff = xSqlDiff & " WM_FDB画像情報." & agstrColumunNameGazou(xIdxColumun) & " <> " & xstrTableNameMaster & "." & agstrColumunNameGazou(xIdxColumun)
                next 
                xSql = xSql & xSqlDiff & "     )"
                xSql = xSql & " )"
                xSql = xSql & " OR "

                '変更無しチェック（キーが同一データ無しを確認）
                xSql = xSql & " ( NOT EXISTS (  "
                xSql = xSql & "   SELECT * "
                xSql = xSql & "   FROM WM_FDB画像情報 "
                xSql = xSql & "   WHERE "
                xSql = xSql & "     WM_FDB画像情報.SESSIONID = '" & Session.SessionID & "'"
			    if agblTblFlg=1 then
                    xSql = xSql & "     AND WM_FDB画像情報.業者CD = " & xstrTableNameMaster & ".企業CD  "
                else
                    xSql = xSql & "     AND WM_FDB画像情報.業者CD = " & xstrTableNameMaster & ".業者CD  "
                end if
                xSql = xSql & "     AND WM_FDB画像情報.メーカーコード = " & xstrTableNameMaster & ".メーカーコード  "
                xSql = xSql & "     AND WM_FDB画像情報.メーカープライベートコード = " & xstrTableNameMaster & ".メーカープライベートコード  "
                xSql = xSql & "     AND WM_FDB画像情報.共通商品コード = " & xstrTableNameMaster & ".共通商品コード  "
                xSql = xSql & "     AND WM_FDB画像情報.画像区分 = " & xstrTableNameMaster & ".画像区分 "
                xSql = xSql & "     )"
                xSql = xSql & " )"
                xSql = xSql & " )"

			    call xDebugLog("crwcommon.asp","afInsertRireki_Must",3,Request("wkMakerCd"),Request("wkMakerPrvCd"),Request("wkCmGoodsCd"),xSql) '★★★デバッグログ
			    objConn.execute xSql
			    if err<>0 then
				    objConn.RollbackTrans
				    call csOutputLogTxt(err.number, "afInsertRireki_Must(crwcommon.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf020")
				    call xDebugLog("crwcommon.asp","afInsertRireki_Must",2,Request("wkMakerCd"),Request("wkMakerPrvCd"),Request("wkCmGoodsCd"),xSql) '★★★デバッグログ
			    exit function
			    end if
			    'L_ﾛｸﾞに登録
			    call csInsLog(0,xSql,1,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
		end select

    	afInsertRireki_Must = true

    end if

End Function
%>

<%
Sub asDeleteRireki()
'************************************************************************
'*  関数名　　: asDeleteRireki() 
'*  版数　　　: 001
'*  機能概要　: 履歴テーブル削除
'*  引数　　　: なし
'*  戻り値　　: なし
'*  備考　　　:
'*  更新履歴　: 2009/11/04 Rev 9.11.4 新規作成  by 橋本
'*          　: 2010/01/18 Rev 10.1.18 外食全企業登録対応 by 池松
'************************************************************************
	Dim xSql
	Dim xCount
	Dim xTempArr()
	Dim xResult
	Dim xIdx
	Dim xWhere
	
	xWhere = ""
	
	on error resume next
	
	'削除対象の変更日付を商品情報基本の履歴Tより取得する
	if agblTblFlg=1 then
		xSql = "SELECT 変更日付 FROM " & agRirekiTableName(0) & "_企業"
		xSql = xSql & " WHERE 企業CD=" & agstrGyosyaCd
	else
		xSql = "SELECT 変更日付 FROM " & agRirekiTableName(0)
		xSql = xSql & " WHERE 業者CD=" & agstrGyosyaCd
	end if
	xSql = xSql & " AND メーカーコード='" & Request("wkMakerCd") & "'"
	xSql = xSql & " AND メーカープライベートコード='" & Request("wkMakerPrvCd") & "'"
	xSql = xSql & " AND 共通商品コード='" & Request("wkCmGoodsCd") & "'"
	xSql = xSql & " ORDER BY 変更日付"
	xResult = cfMkArraySearchData(xSql,xCount,xTempArr,false)
	select case xResult
	case SQL_NG
		call csOutputLogTxt(err.number, "asDeleteRireki(crwcommon.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf020")
		exit Sub
	case SQL_DATA_NONE
		'既存履歴が1件も存在しない
		exit sub
	case SQL_SUCCESS
		'既存履歴があり、保持件数を超えている場合、古いものから履歴を削除		
		if cint(xCount)<>0 and cint(xCount)>cint(agintRirekiMax) then
			for xIdx = 0 to (cint(xCount) - cint(agintRirekiMax)) - 1
				if xIdx = 0 then
				    xWhere = "AND 変更日付 = '" & xTempArr(0, xIdx) & "' "
				else
				    xWhere = xWhere & "OR 変更日付 = '" & xTempArr(0, xIdx) & "' "
				end if
			next
		end if
	end select
	
	for xIdx=0 to 16
		If xIdx <> 14 And xIdx <> 15 Then
			if cint(xCount)<>0 and cint(xCount)>cint(agintRirekiMax) then
				if agblTblFlg=1 then
					xSql = "DELETE FROM " & agRirekiTableName(xIdx) & "_企業"
					xSql = xSql & " WHERE 企業CD=" & agstrGyosyaCd
				else
					xSql = "DELETE FROM " & agRirekiTableName(xIdx)
					xSql = xSql & " WHERE 業者CD=" & agstrGyosyaCd
				end if
				xSql = xSql & " AND メーカーコード='" & Request("wkMakerCd") & "'"
				xSql = xSql & " AND メーカープライベートコード='" & Request("wkMakerPrvCd") & "'"
				xSql = xSql & " AND 共通商品コード='" & Request("wkCmGoodsCd") & "'"
				xSql = xSql & xWhere
				call xDebugLog("crwcommon.asp","asDeleteRireki",3,Request("wkMakerCd"),Request("wkMakerPrvCd"),Request("wkCmGoodsCd"),xSql) '★★★デバッグログ
				objConn.execute xSql
				if err<>0 then
					objConn.RollbackTrans
					call csOutputLogTxt(err.number, "asDeleteRireki(crwcommon.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf020")
					call xDebugLog("crwcommon.asp","asDeleteRireki",2,Request("wkMakerCd"),Request("wkMakerPrvCd"),Request("wkCmGoodsCd"),xSql) '★★★デバッグログ
					exit Sub
				end if
			end if
		End If
	next
	
	'FDB公開商品T履歴削除
	if cint(xCount)<>0 and cint(xCount)>cint(agintRirekiMax) then
		xSql = "DELETE FROM " & agRirekiTableName(14)
		xSql = xSql & " WHERE ASPITﾒｰｶｰCD=" & agAspitMakerCD
		xSql = xSql & " AND メーカーコード='" & Request("wkMakerCd") & "'"
		xSql = xSql & " AND メーカープライベートコード='" & Request("wkMakerPrvCd") & "'"
		xSql = xSql & " AND 共通商品コード='" & Request("wkCmGoodsCd") & "'"
		xSql = xSql & xWhere
		call xDebugLog("crwcommon.asp","asDeleteRireki",3,Request("wkMakerCd"),Request("wkMakerPrvCd"),Request("wkCmGoodsCd"),xSql) '★★★デバッグログ
		objConn.execute xSql
		if err<>0 then
			objConn.RollbackTrans
			call csOutputLogTxt(err.number, "asDeleteRireki(crwcommon.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf020")
			call xDebugLog("crwcommon.asp","asDeleteRireki",2,Request("wkMakerCd"),Request("wkMakerPrvCd"),Request("wkCmGoodsCd"),xSql) '★★★デバッグログ
			exit Sub
		end if
	end if
	
	'FDB公開商品T履歴削除
	if cint(xCount)<>0 and cint(xCount)>cint(agintRirekiMax) then
		xSql = "DELETE FROM " & agRirekiTableName(15)
		if cstr(SESSION("wk_ComType")) = CON_MAKERKBN then
			xSql = xSql & " WHERE 業者CD=0 AND 企業CD=0 " 'メーカーのときは企業全体設定のみ削除
		else
			xSql = xSql & " WHERE 業者CD=0 " '業者のときは企業設定を全部削除
		end if
		xSql = xSql & " AND メーカーコード='" & Request("wkMakerCd") & "'"
		xSql = xSql & " AND メーカープライベートコード='" & Request("wkMakerPrvCd") & "'"
		xSql = xSql & " AND 共通商品コード='" & Request("wkCmGoodsCd") & "'"
		xSql = xSql & xWhere
		call xDebugLog("crwcommon.asp","asDeleteRireki",3,Request("wkMakerCd"),Request("wkMakerPrvCd"),Request("wkCmGoodsCd"),xSql)
		objConn.execute xSql
		if err<>0 then
			objConn.RollbackTrans
			call csOutputLogTxt(err.number, "asDeleteRireki(crwcommon.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf020")
			call xDebugLog("crwcommon.asp","asDeleteRireki",2,Request("wkMakerCd"),Request("wkMakerPrvCd"),Request("wkCmGoodsCd"),xSql) '★★★デバッグログ
			exit Sub
		end if
	end if
	
End Sub
%>

<%
Sub asGetKigyoMaster()
'************************************************************************
'*  関数名　　: asGetKigyoMaster() 
'*  版数　　　: 001
'*  機能概要　: M_FDB商品情報_商品基本他_企業情報取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/11/04  新規作成  by 橋本
'************************************************************************
Dim xSql
Dim xCount
DIm xData()
Dim xIdx

	xSql = "SELECT * FROM M_FDB商品情報_商品基本他_企業 "
	xSql = xSql & " WHERE 企業CD=" & agstrGyosyaCD
	xSql = xSql & " AND メーカーコード='" & Request("wkMakerCd") & "'"
	xSql = xSql & " AND メーカープライベートコード='" & Request("wkMakerPrvCd") & "'"
	xSql = xSql & " AND 共通商品コード='" & Request("wkCmGoodsCd") & "'"
	select case cfMkArraySearchData(xSql,xCount,xData,false)
	case SQL_NG
		call csOutputLogTxt(err.number, "asGetKigyoMaster(crwcommon.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf020")
		call asDisplayMsg(99)
		exit sub
	case SQL_DATA_NONE
		agblTblFlg = 0
	case SQL_SUCCESS 
		agblTblFlg = 1
	end select
	
End Sub
%>

<%
function asGetKanrenUserId()
'************************************************************************
'*  関数名　　: asGetKanrenUserId() 
'*  版数　　　: 001
'*  機能概要　: 関連ﾕｰｻﾞID情報取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/11/04  新規作成  by 橋本
'*			  : 2014/06/26 Rev 14.6.19 食の安心２次対応  by 鶴田
'************************************************************************
Dim xSql
Dim xTemp
Dim xData()

	asGetKanrenUserId = false

	xSql = "SELECT M_ﾒｰｶｰ.ﾒｰｶｰCD,M_ﾒｰｶｰ.ﾒｰｶｰ名称,M_ﾒｰｶｰ.ﾒｰｶｰ略称,M_ﾒｰｶｰ.ﾒｰｶｰｶﾅ名称,"
	xSql = xSql & " M_ﾒｰｶｰ.ﾒｰｶｰ略称ｶﾅ名称,M_ﾒｰｶｰ.ﾒｰｶｰｺｰﾄﾞ区分,M_ﾕｰｻﾞ関連付け.関連ﾕｰｻﾞID,M_ﾒｰｶｰ.ASPITﾒｰｶｰCD"
	xSql = xSql & " FROM M_ﾕｰｻﾞ関連付け"
	xSql = xSql & " INNER JOIN M_ﾒｰｶｰ ON M_ﾕｰｻﾞ関連付け.関連企業CD=M_ﾒｰｶｰ.ASPITﾒｰｶｰCD"
	xSql = xSql & " WHERE M_ﾕｰｻﾞ関連付け.ﾕｰｻﾞID = '" & SESSION("LogonID") & "'"
	xSql = xSql & " AND M_ﾕｰｻﾞ関連付け.企業CD = " & SESSION("wk_ComCd")
'2014/06/27 Add Start 食の安心二次
    If Request("MakerCd") <> ""  Then
    	xSql = xSql & " AND M_ﾒｰｶｰ.ﾒｰｶｰCD = " & Request("MakerCd")
    End If
'2014/06/27 Add End

	select case cfMkArraySearchData(xSql,xTemp,xData,false)
	case SQL_NG
		call csOutputLogTxt(err.number, "asGetMakerCode(crwcommon.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf020")
		call asDisplayMsg(99)
		exit function
	case SQL_DATA_NONE
		asGetKanrenUserId = true
		exit function
	case SQL_SUCCESS
		agstrGyosyaCD = 0
		agstrMakerCD = xData(0,0)
		agstrMakerNM = xData(1,0)			
		agstrMakerNMRyaku = xData(2,0)
		agstrMakerNMKana = xData(3,0)
		agstrMakerNMRyakuKana = xData(4,0)
		agstrMakerCDkbn = xData(5,0)
		agKanrenUserID = xData(6,0)
		agAspitMakerCD = xData(7,0)
	end select
		
	asGetKanrenUserId = true

end function
%>

<%
Function afGetRirekiMAX()
'************************************************************************
'*  関数名　　: afGetRirekiMAX() 
'*  版数　　　: 001
'*  機能概要　: 履歴保持件数を取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/11/04  新規作成  by 橋本
'************************************************************************
Dim xSql
Dim xCount
DIm xData()
Dim xIdx

	xSql = "SELECT 履歴件数 FROM M_FDBｺﾝﾄﾛｰﾙ"
	xSql = xSql & " WHERE Rec_Key=1"
	select case cfMkArraySearchData(xSql,xCount,xData,false)
	case SQL_NG,SQL_DATA_NONE
		call csOutputLogTxt(err.number, "afGetRirekiMAX(crwcommon.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf020")
		afGetRirekiMAX=false
	case SQL_SUCCESS 
		agintRirekiMax = xData(0,0)
		afGetRirekiMAX=true
	end select
	
End Function
%>

<%
Function afUpdateAllergenTable(Byval makerCd, ByVal makerPrvCd, Byval comItemCd)
'************************************************************************
'*  関数名　　: afUpdateAllergenTable
'*  版数　　　: 001
'*  機能概要　: 推奨以下のアレルギー物質確認実施(アレルゲンT)自動更新
'*  引数　　　: makerCd:メーカーコード
'*            : makerPrvCd:メーカープライベートコード
'*            : comItemCd :共通商品コード
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/11/04  新規作成  by 池松
'*			  : 2014/05/08 Rev 14.4.24 食の安心１次対応 (DB項目追加他) by 鶴田
'************************************************************************
Dim xSql
Dim xTemp
Dim xData()
Dim xResult
Dim xIdx
Dim AlCheckFlg
Dim noCheckCnt
	
	xSql = ""
	xSql = xSql & "SELECT 項目名"
	xSql = xSql & "  FROM (SELECT *"
	xSql = xSql & "          FROM M_FDBﾏｽﾀ項目名管理 "
	xSql = xSql & "         WHERE 登録ﾃｰﾌﾞﾙ名 = 'M_FDB商品情報_アレルゲン他' "
	xSql = xSql & "           AND 表示順 BETWEEN 177 and 197 "
	xSql = xSql & "           AND ｶﾃｺﾞﾘｰCD = '6' "
	xSql = xSql & "         UNION ALL "
	xSql = xSql & "        SELECT *"
	xSql = xSql & "          FROM M_FDBﾏｽﾀ項目名管理_特定ﾕｰｻﾞ専用 "
	xSql = xSql & "         WHERE 登録ﾃｰﾌﾞﾙ名 = 'M_FDB商品情報_ｱﾚﾙｹﾞﾝ他_特定ﾕｰｻﾞ専用' "
	xSql = xSql & "           AND 表示順 = 176 "
	xSql = xSql & "           AND ｶﾃｺﾞﾘｰCD = '6' "
	xSql = xSql & "           AND EXISTS"
	xSql = xSql & "               (SELECT *"
	xSql = xSql & "                  FROM MNT_FDB特定ﾕｰｻﾞ"
	xSql = xSql & "                 WHERE 利用者区分 = " & CStr(SESSION("wk_ComType"))
	xSql = xSql & "                   AND 企業CD = " & CStr(SESSION("wk_ComCD"))
	xSql = xSql & "               )"
	xSql = xSql & "       ) AS M_FDBﾏｽﾀ項目名管理"
	
	xSql = xSql & " ORDER BY 表示順"
	select case cfMkArraySearchData(xSql,xTemp,xData,false)
	case SQL_NG
		call csOutputLogTxt(err.number, "afUpdateAllergenTable(crwcommon.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf020")
		call asDisplayMsg(99)
		exit function
	case SQL_SUCCESS 
		AlCheckFlg = 9
		xSql = ""
		for xIdx = 0  to ubound(xData, 2)
			if xSql = "" then
				xSql = "SELECT [" & xData(0,xIdx) & "]"
			else
				xSql = xSql & ",[" & xData(0,xIdx) & "]"
			end if 
		next
		xSql = xSql & " FROM WM_FDB商品情報_アレルゲン他 "
		xSql = xSql & " WHERE SESSIONID='" & Session.SessionID & "'"
		xSql = xSql & " AND 作成日時='" & agstrWkTime & "'"
		xSql = xSql & " AND 業者CD=" & agstrGyosyaCd
		xSql = xSql & " AND メーカーコード='" & makerCd & "'"
		xSql = xSql & " AND メーカープライベートコード='" & makerPrvCd & "'"
		xSql = xSql & " AND 共通商品コード='" & comItemCd & "'"
		
		select case cfMkArraySearchData(xSql,xTemp,xData,false)
		case SQL_NG
			call csOutputLogTxt(err.number, "afUpdateAllergenTable(crwcommon.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf020")
			call asDisplayMsg(99)
			exit function
		case SQL_SUCCESS 
			noCheckCnt = 0
			for xIdx = 0 to ubound(xData)
				if xData(xIdx, 0) = "0" or isNull(xData(xIdx,0)) then
					'未入力
					noCheckCnt = noCheckCnt + 1
				else
					'含む/含まない
					AlCheckFlg = 2
				end if
			next
		end select
	end select
	
	if noCheckCnt = 0 then
		'全て実施
		AlCheckFlg = 1
	elseif cint(noCheckCnt) = ubound(xData) + 1 then
		'実施していない
		AlCheckFlg = 9
	end if
	
	'UPDATE
	xSql = "UPDATE WM_FDB商品情報_アレルゲン他 SET "
	xSql = xSql & "推奨以下のアレルギー物質確認実施 = " & AlCheckFlg
	xSql = xSql & " WHERE SESSIONID='" & Session.SessionID & "'"
	xSql = xSql & " AND 作成日時='" & agstrWkTime & "'"
	xSql = xSql & " AND 業者CD=" & agstrGyosyaCd
	xSql = xSql & " AND メーカーコード='" & makerCd & "'"
	xSql = xSql & " AND メーカープライベートコード='" & makerPrvCd & "'"
	xSql = xSql & " AND 共通商品コード='" & comItemCd & "'"
	call xDebugLog("crwcommon.asp","afUpdateAllergenTable",3,makerCd,makerPrvCd,comItemCd,xSql) '★★★デバッグログ
	objConn.execute xSql
	if err<>0 then
		objConn.RollbackTrans
		call csOutputLogTxt(err.number, "afUpdateAllergenTable(crwcommon.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf020")
		call asDisplayMsg(99)
		call xDebugLog("crwcommon.asp","afUpdateAllergenTable",2,makerCd,makerPrvCd,comItemCd,xSql) '★★★デバッグログ
		exit function
	end if
	
end function

Function afUpdateMaker()
'************************************************************************
'*  関数名　　: afUpdateMaker() 
'*  機能概要　: HTML情報をﾜｰｸﾃｰﾌﾞﾙにUpdate（ﾒｰｶｰ登録商品）
'*  引数　　　: 無し
'*  戻り値　　: True：正常、False：異常
'*  備考　　　:
'*  更新履歴　: 2009/04/09 Rev 9.4.9 新規作成  by 土井
'*            : 2010/01/18 Rev 10.1.18 全外食企業登録対応 by 池松
'*            : Rev 12.11.9  情報公開可能年月日を考慮してしまう不具合を修正 by 田坂
'************************************************************************
Dim xSql
Dim xTemp
Dim xResult
Dim xCtgryData	'入力ﾃﾞｰﾀ
Dim xData
Dim xGyoushaFlg
Dim xIdx
Dim xTemp2()

Dim xSentakuNm    'ﾁｪｯｸ選択業者名称

	afUpdateMaker = false

	on error resume next
	
	xCtgryData = Split(Request("hidCtgryData"),",")
	xData = Split(Trim(Request("hidGSentaku")),",")
	
	xSentakuNm = Split(Trim(Request("hidGSentakuNm")),",")
	xGyoushaFlg = Split(Trim(Request("hidGyoushaFlg")),",")	
	
	if Not cfConnectDatabase then exit function

	objConn.BeginTrans
	call xDebugLog("crwcommon.asp","afUpdateMaker",0,"","","","") '★★★デバッグログ
	
	'Delete文
	xSql = "DELETE FROM WM_FDBﾒｰｶｰ登録商品_IN "
	xSql = xSql & " WHERE SESSIONID='" & Session.SessionID & "'"
	xSql = xSql & " AND 作成日時='" & agstrWkTime & "'"
	xSql = xSql & " AND ASPITﾒｰｶｰCD=" & agAspitMakerCD
	xSql = xSql & " AND メーカーコード='" & agstrMakerCD & "'"
	xSql = xSql & " AND メーカープライベートコード='" & agstrMakerPrvCD & "'"
	xSql = xSql & " AND 共通商品コード='" & agstrCmGoodsCD & "'"
	call xDebugLog("crwcommon.asp","afUpdateMaker",3,agstrMakerCD,agstrMakerPrvCD,agstrCmGoodsCD,xSql) '★★★デバッグログ
	objConn.execute xSql
	if err<>0 then
		objConn.RollbackTrans
		call csOutputLogTxt(err.number, "afUpdateMaker(crwcommon.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf020")
		call asDisplayMsg(99)
		call xDebugLog("crwcommon.asp","afUpdateMaker",2,agstrMakerCD,agstrMakerPrvCD,agstrCmGoodsCD,xSql) '★★★デバッグログ
		exit function
	end if
	
	'FDB公開商品 Delete
	xSql = "DELETE FROM WM_FDB公開商品設定 "
	xSql = xSql & " WHERE SESSIONID='" & Session.SessionID & "'"
	xSql = xSql & " AND 作成日時='" & agstrWkTime & "'"
	if cstr(SESSION("wk_ComType")) = CON_MAKERKBN then
		xSql = xSql & " AND 業者CD=0 AND 企業CD=0 " 'メーカーのときは企業全体設定のみ削除
	else
		xSql = xSql & " AND 業者CD=0 " '業者のときは企業設定を全部削除
	end if
	xSql = xSql & " AND メーカーコード='" & agstrMakerCD & "'"
	xSql = xSql & " AND メーカープライベートコード='" & agstrMakerPrvCD & "'"
	xSql = xSql & " AND 共通商品コード='" & agstrCmGoodsCD & "'"
	call xDebugLog("crwcommon.asp","afUpdateMaker",3,agstrMakerCD,agstrMakerPrvCD,agstrCmGoodsCD,xSql) '★★★デバッグログ
	objConn.execute xSql
	if err<>0 then
		objConn.RollbackTrans
		call csOutputLogTxt(err.number, "afUpdateMaker(crwcommon.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf020")
		call asDisplayMsg(99)
		call xDebugLog("crwcommon.asp","afUpdateMaker",2,agstrMakerCD,agstrMakerPrvCD,agstrCmGoodsCD,xSql) '★★★デバッグログ
		exit function
	end if
	
	
	for xIdx = 0 to ubound(xData)
		if Trim(xData(xIdx)) = "" or isnull(Trim(xData(xIdx))) then
		else
			
			select case CStr(Trim(xGyoushaFlg(xIdx)))
			case "0"
				'企業の場合、"WM_FDB公開商品設定" に登録を行う
				xSql = "INSERT INTO WM_FDB公開商品設定(SESSIONID, 作成日時, 仕入先CD, 企業CD, 業者CD, メーカーコード, メーカープライベートコード, "
				xSql = xSql & "共通商品コード,ﾕｰｻﾞID, 更新日付) VALUES("
				xSql = xSql & "'" & Session.SessionID & "', '" & agstrWkTime & "', "
				if cstr(SESSION("wk_ComType")) = CON_SIIRE then '仕入先ﾛｸﾞｲﾝでﾒｰｶｰ成りすましの場合
					xSql = xSql & SESSION("wk_ComCd") & ","
				else
					xSql = xSql & "0, "
				end if	
				xSql = xSql & xData(xIdx) &", 0, " & agstrMakerCD & ","
				xSql = xSql & "'" & agstrMakerPrvCD & "','" & agstrCmGoodsCD & "', "
				if agKanrenUserID<>"" then
					xSql = xSql & "'" & agKanrenUserID & "', '" & agstrWkTime & "')"
				else
					xSql = xSql & "'" & SESSION("LogonID") & "', '" & agstrWkTime & "')"
				end if
			case else
				xSql = "INSERT INTO WM_FDBﾒｰｶｰ登録商品_IN(SESSIONID, 作成日時, ASPITﾒｰｶｰCD, メーカーコード, メーカープライベートコード, "
				xSql = xSql & "共通商品コード, 指定業者CD, 非公開ﾌﾗｸﾞ, ﾌｧｲﾈｯﾄﾌﾗｸﾞ,ﾕｰｻﾞID, 更新日付) VALUES("
				xSql = xSql & "'" & Session.SessionID & "', '" & agstrWkTime & "'," & agAspitMakerCD & ",'" & agstrMakerCD & "',"
				xSql = xSql & "'" & agstrMakerPrvCD & "','" & agstrCmGoodsCD & "', " & xData(xIdx) & ", 0, 0, "
				if agKanrenUserID<>"" then
					xSql = xSql & "'" & agKanrenUserID & "', '" & agstrWkTime & "')"
				else
					xSql = xSql & "'" & SESSION("LogonID") & "', '" & agstrWkTime & "')"
				end if
			end select
			call xDebugLog("crwcommon.asp","afUpdateMaker",3,agstrMakerCD,agstrMakerPrvCD,agstrCmGoodsCD,xSql) '★★★デバッグログ
			objConn.execute xSql
			if err<>0 then
				objConn.RollbackTrans
				call csOutputLogTxt(err.number, "afUpdateMaker(crwcommon.asp):" & err.Description & "【SQL】" & xSql, "Error","fmf020")
				call asDisplayMsg(99)
				call xDebugLog("crwcommon.asp","afUpdateMaker",2,agstrMakerCD,agstrMakerPrvCD,agstrCmGoodsCD,xSql) '★★★デバッグログ
				exit function
			end if
		end if
	next
	
	objConn.CommitTrans
	call xDebugLog("crwcommon.asp","afUpdateMaker",1,"","","","") '★★★デバッグログ
	
	afUpdateMaker = true

End Function
%>

<%
Sub xDebugLog(Byval fileName,Byval functionName,Byval processCd,Byval makerCd, ByVal makerPrvCd, Byval comItemCd,Byval xSql)
'************************************************************************
'*  関数名　　: xDebugLog
'*  版数　　　: 001
'*  機能概要　: デバッグログの出力
'*  引数　　　: fileName:ﾌｧｲﾙ名
'*      　　　: functionName :関数名
'*      　　　: processName :処理内容
'*      　　　: makerCd     :メーカーコード
'*            : makerPrvCd  :メーカープライベートコード
'*            : comItemCd   :共通商品コード
'*            : xSql        :SQL内容
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2010/06/16  新規作成  by 西野
'*  更新履歴　: 2010/10/26  ログファイル名をsessionid⇒ﾕｰｻﾞIDに変更 by M.Iiduka
'************************************************************************
Dim putlogFlg '出力フラグ 0:未出力 1:出力
Dim processName

	Select Case processCd
	Case "0"
		processName = " ≪トランザクション開始≫"
	Case "1"
		processName = " ≪コミット≫"
	Case "2"
		processName = " ≪ロールバック≫"
	Case "3"
		processName = " ≪SQL実行≫"
	End Select
	
	'出力フラグセット
	putlogFlg = 1
	
	If putlogFlg = 1 Then
		Call csOutputLogTxt(err.number, "【関数名】" & functionName & "(" & fileName & "):" & processName & _
		                                "【ﾒｰｶｰｺｰﾄﾞ】" & makerCd & "【ﾒｰｶｰﾌﾟﾗｲﾍﾞｰﾄｺｰﾄﾞ】" & makerPrvCd & "【共通商品ｺｰﾄﾞ】" & comItemCd & _
		                                "【SQL】" & xSql & "【ｴﾗｰ内容】" & err.Description , "Debug","fmf020" & "_" & SESSION("LogonID") & DatePart("yyyy",now) & right("0" & DatePart("m",now),2) )
	End If

End Sub
%>