/* このファイルの修正時はtc_calender_js.aspを更新すること！！ */
var G_CON_TC_SEISAN_PLANED_ACTUAL = 0; //生産計画・実績
//機能概要 カレンダーAjaxURL取得関数
function cfGetTcCalenderUrl(vType) {
	var xstrAjaxUrl;
	switch(vType) {
	case G_CON_TC_SEISAN_PLANED_ACTUAL:
		xstrAjaxUrl = "../../../food/tc/common/calender/tc_calender_seisan_planed_actual_ajax.asp";
		break;
	default:
		xstrAjaxUrl = "";
		break;
	}
	return xstrAjaxUrl;
}
//機能概要 カレンダーオブジェクト取得関数
function cfGetTcCalenderObj(vType) {
	var _TcCalenderObj = {
		 "intType"			: vType
		,"strCalenderId"	: "tcCalendar"
		,"intDivWidth"		: 320
		,"intTop"			: 10
		,"intLeft"			: 10
		,"blnIsSecond"		: false
		,"intFcMode"		: 0
		,"intTenpoKbn"		: 9
		,"strKitenDay"		: ""
		,"strKigyoId"		: ""
		,"strTenpoId"		: ""
		,"strNameFrom"		: "対象期間From"
		,"strIdFromY"		: "idFromY"
		,"strIdFromM"		: "idFromM"
		,"strIdFromD"		: "idFromD"
		,"intMinYearFrom"	: 1900
		,"intMinMonthFrom"	: 1
		,"intMaxYearFrom"	: 2999
		,"intMaxMonthFrom"	: 12
		,"callbackFrom"		: function() {}
		,"callbackFrom1"	: function() {}
		,"callbackFrom2"	: function() {}
		,"strNameTo"		: "対象期間To"
		,"strIdToY"			: "idToY"
		,"strIdToM"			: "idToM"
		,"strIdToD"			: "idToD"
		,"intMinYearTo"		: 1900
		,"intMinMonthTo"	: 1
		,"intMaxYearTo"		: 2999
		,"intMaxMonthTo"	: 12
		,"callbackTo"		: function() {}
		,"callbackTo1"		: function() {}
		,"callbackTo2"		: function() {}
		,"status"			: ""
		,"sendData"			: {}
	};
	_TcCalenderObj.createSendData = function() {
		var xstrKigyo = "0";
		var xstrTenpo = "0";
		if (this.strKigyoId != "") {
			xstrKigyo = $("#" + this.strKigyoId).val();
		}
		if (this.strTenpoId != "") {
			var $strTenpo = $("#" + this.strTenpoId);
			if ($strTenpo.prop("multiple")) {
				xstrTenpo = $strTenpo.val().join();
			} else {
				xstrTenpo = $strTenpo.val();
			}
		}
		this.sendData = {
			  strSecond		: (this.blnIsSecond ? "Second" : "")
			, intFcMode		: this.intFcMode
			, intTenpoKbn	: this.intTenpoKbn
			, strKitenDay	: this.strKitenDay
			, strKigyo		: xstrKigyo
			, strTenpo		: xstrTenpo
		};
		return this.sendData;
	}
	_TcCalenderObj.showFrom = function() {
		this.status = "showFrom";
		this.createSendData();
		this.sendData.strNengetsu = $("#" + this.strIdFromY).val() + "/" + $("#" + this.strIdFromM).val();
		this.sendData.intMinYear = this.intMinYearFrom;
		this.sendData.intMinMonth = this.intMinMonthFrom;
		this.sendData.intMaxYear = this.intMaxYearFrom;
		this.sendData.intMaxMonth = this.intMaxMonthFrom;
		this.showTcCalenderAjax();
	};
	_TcCalenderObj.showTo = function() {
		this.status = "showTo";
		this.createSendData();
		this.sendData.strNengetsu = $("#" + this.strIdToY).val() + "/" + $("#" + this.strIdToM).val();
		this.sendData.intMinYear = this.intMinYearTo;
		this.sendData.intMinMonth = this.intMinMonthTo;
		this.sendData.intMaxYear = this.intMaxYearTo;
		this.sendData.intMaxMonth = this.intMaxMonthTo;
		this.showTcCalenderAjax();
	};
	_TcCalenderObj.show = function() {
		this.status = "showFrom";
		this.createSendData();
		this.sendData.strNengetsu = $("#" + this.strIdFromY).val() + "/" + $("#" + this.strIdFromM).val();
		this.sendData.intMinYear = this.intMinYearFrom;
		this.sendData.intMinMonth = this.intMinMonthFrom;
		this.sendData.intMaxYear = this.intMaxYearFrom;
		this.sendData.intMaxMonth = this.intMaxMonthFrom;
		this.showTcCalenderAjax();
	};
	_TcCalenderObj.showPrev = function() {
		var xDate = cfDateAdd('m', -1, _TcCalenderObj.sendData.strNengetsu + "/01");
		_TcCalenderObj.sendData.strNengetsu = xDate.substring(0, 7)
		_TcCalenderObj.showTcCalenderAjax();
	};
	_TcCalenderObj.showNext = function() {
		var xDate = cfDateAdd('m', 1, _TcCalenderObj.sendData.strNengetsu + "/01");
		_TcCalenderObj.sendData.strNengetsu = xDate.substring(0, 7)
		_TcCalenderObj.showTcCalenderAjax();
	};
	_TcCalenderObj.setDate = function(vTdObj) {
		var xstrDate = $(vTdObj).find(".hidDay").val();
		switch(this.status) {
		case "showFrom":
		case "show":
			this.setDateLogic(xstrDate, true, this.callbackFrom);
			return;
		case "showTo":
			this.setDateLogic(xstrDate, false, this.callbackTo);
			return;
		}
	};
	_TcCalenderObj.setDateValue1 = function(vTdObj) {
		var xstrDate = $(vTdObj).parent().parent().parent().parent().find(".hidDay").val();
		switch(this.status) {
		case "showFrom":
		case "show":
			this.setDateLogic(xstrDate, true, this.callbackFrom1);
			return;
		case "showTo":
			this.setDateLogic(xstrDate, false, this.callbackTo1);
			return;
		}
	};
	_TcCalenderObj.setDateValue2 = function(vTdObj) {
		var xstrDate = $(vTdObj).parent().parent().parent().parent().find(".hidDay").val();
		switch(this.status) {
		case "showFrom":
		case "show":
			this.setDateLogic(xstrDate, true, this.callbackFrom2);
			return;
		case "showTo":
			this.setDateLogic(xstrDate, false, this.callbackTo2);
			return;
		}
	};
	_TcCalenderObj.setDateLogic = function(vstrDate, vIsFrom, vCallBackFunc) {
		if (vIsFrom) {
			$("#" + this.strIdFromY).val(vstrDate.substring(0, 4));
			$("#" + this.strIdFromM).val(vstrDate.substring(5, 7));
			$("#" + this.strIdFromD).val(vstrDate.substring(8, 10));
		} else {
			$("#" + this.strIdToY).val(vstrDate.substring(0, 4));
			$("#" + this.strIdToM).val(vstrDate.substring(5, 7));
			$("#" + this.strIdToD).val(vstrDate.substring(8, 10));
		}
		vCallBackFunc();
		if (this.blnIsSecond) {
			cfClosePopupSecond();
		} else {
			cfClosePopup();
		}
		if (this.status == "show") {
			this.showTo();
		}
	};
	_TcCalenderObj.showTcCalenderAjax = function(vText, vIsFrom, vIsFirst) {
		var xMinNengetsu = this.sendData.intMinYear + "/" + cfRight("0" + this.sendData.intMinMonth, 2);
		if (this.sendData.strNengetsu < xMinNengetsu) {
			this.sendData.strNengetsu = xMinNengetsu
		}
		var xMaxNengetsu = this.sendData.intMaxYear + "/" + cfRight("0" + this.sendData.intMaxMonth, 2);
		if (this.sendData.strNengetsu > xMaxNengetsu) {
			this.sendData.strNengetsu = xMaxNengetsu
		}
		var xId = "divCalendar_" + this.strCalenderId + "_" + (this.blnIsSecond ? 2 : 1);
		var $divCalendar = $("#" + xId);
		var xIsFirst = true;
		if ($divCalendar.length === 1) {
			xIsFirst = false;
		} else if ($divCalendar.length > 1) {
			$divCalendar.remove();
		}
		var xOptions = {
			  url		: cfGetTcCalenderUrl(this.intType)
			, cache		: false
			, data		: this.sendData
			, timeout	: 10000
			, type		: "POST"
		};
		csAspitAjax({
			 name    : "showTcCalenderAjax"
			,url     : cfGetTcCalenderUrl(this.intType)
			,data    : this.sendData
			,success : function(text) {_TcCalenderObj.showTcCalender_Do(text, xIsFirst);}
			,error   : function(text) {_TcCalenderObj.showTcCalender_Fail(text, xIsFirst);}
		});
	}
	
	_TcCalenderObj.showTcCalender_Fail = function(vText, vIsFirst) {
		if (window.console) {
			window.console.log(vText);
		}
		this.showTcCalender_Do("処理がタイムアウトになりました。<br>時間をおいて再度実行してください。", vIsFirst);
	};
	_TcCalenderObj.showTcCalender_Do = function(vText, vIsFirst) {
		if (vText === "") {
			return;
		}
		var xCalName;
		switch(this.status) {
		case "showFrom":
		case "show":
			xCalName = this.strNameFrom;
			break;
		case "showTo":
			xCalName = this.strNameTo;
			break;
		}
		var xId = "divCalendar_" + this.strCalenderId + "_" + (this.blnIsSecond ? 2 : 1);
		var $div = $("#" + xId);
		if (vIsFirst) {
			var xDiv = "";
			xDiv = xDiv + "<div id='" + xId + "' class='PopupWrapper" + (this.blnIsSecond ? "Second" : "") + " divLayerBase' style='width:" + this.intDivWidth + "px'>";
			xDiv = xDiv + vText;
			xDiv = xDiv + "</div>";
			$("#idPopupBackgroundWrapper").after(xDiv);
		} else {
			$div.html(vText);
		}
		$("#" + xId +" span.calName").text(xCalName);
		$("#" + xId +" td.cell_PrevMonth").click(_TcCalenderObj.showPrev);
		$("#" + xId +" td.cell_NextMonth").click(_TcCalenderObj.showNext);
		$("#" + xId +" td.cell_setDate").click(function(){_TcCalenderObj.setDate(this)});
		$("#" + xId +" td.cell_setDateValue1").click(function(){_TcCalenderObj.setDateValue1(this)});
		$("#" + xId +" td.cell_setDateValue2").click(function(){_TcCalenderObj.setDateValue2(this)});
		if (this.blnIsSecond) {
			cfOpenPopupSecond(xId, this.intTop, this.intLeft);
		} else {
			cfOpenPopup(xId, this.intTop, this.intLeft);
		}
	};
	return _TcCalenderObj;
}

