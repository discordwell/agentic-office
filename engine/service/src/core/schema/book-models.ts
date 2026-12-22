// What each element of a workbook's own parts holds, in the order its schema fixes (ECMA-376 Part 4, the transitional
// schemas), written as in drawn-models.ts.
export const BOOK_MODELS = `
s:Authors author*
s:AutoFilter filterColumn=FilterColumn* sortState=SortState extLst
s:BookView,CellStyle,Cfvo,ChartsheetView,CustomWorkbookView,XmlColumnPr extLst
s:BookViews workbookView=BookView!*
s:Border start=BorderPr end=BorderPr left=BorderPr right=BorderPr top=BorderPr bottom=BorderPr diagonal=BorderPr vertical=BorderPr horizontal=BorderPr
s:BorderPr color
s:Borders border=Border*
s:Cell f v is=Rst extLst
s:CellSmartTag cellSmartTagPr*
s:CellSmartTags cellSmartTag=CellSmartTag!*
s:CellStyleXfs,CellXfs xf=Xf!*
s:CellStyles cellStyle=CellStyle!*
s:CellWatches cellWatch!*
s:CfRule formula* colorScale=ColorScale dataBar=DataBar iconSet=IconSet extLst
s:Chartsheet sheetPr=ChartsheetPr sheetViews=ChartsheetViews! sheetProtection customSheetViews=CustomChartsheetViews pageMargins pageSetup headerFooter=HeaderFooter drawing! legacyDrawing legacyDrawingHF drawingHF picture webPublishItems=WebPublishItems extLst
s:ChartsheetPr tabColor
s:ChartsheetViews sheetView=ChartsheetView!* extLst
s:ColorScale cfvo=Cfvo!* color!*
s:Colors indexedColors=IndexedColors mruColors=MRUColors
s:Cols col!*
s:Comment text=Rst! commentPr=CommentPr
s:CommentList comment=Comment*
s:CommentPr,ControlPr,ObjectPr anchor=ObjectAnchor!
s:Comments authors=Authors! commentList=CommentList! extLst
s:ConditionalFormatting cfRule=CfRule!* extLst
s:Control controlPr=ControlPr
s:Controls control=Control!*
s:CustomChartsheetView pageMargins pageSetup headerFooter=HeaderFooter
s:CustomChartsheetViews customSheetView=CustomChartsheetView*
s:CustomFilters customFilter!*
s:CustomProperties customPr!*
s:CustomSheetView pane selection rowBreaks=PageBreak colBreaks=PageBreak pageMargins printOptions pageSetup headerFooter=HeaderFooter autoFilter=AutoFilter extLst
s:CustomSheetViews customSheetView=CustomSheetView!*
s:CustomWorkbookViews customWorkbookView=CustomWorkbookView!*
s:DataBar cfvo=Cfvo!* color!
s:DataConsolidate dataRefs=DataRefs
s:DataRefs dataRef*
s:DataValidation formula1 formula2
s:DataValidations dataValidation=DataValidation!*
s:DefinedNames definedName*
s:Dxf font=Font numFmt fill=Fill alignment border=Border protection extLst
s:Dxfs dxf=Dxf*
s:ExternalReferences externalReference!*
s:Fill patternFill=PatternFill|gradientFill=GradientFill
s:Fills fill=Fill*
s:FilterColumn filters=Filters|top10,dynamicFilter,colorFilter,iconFilter,extLst|customFilters=CustomFilters
s:Filters filter* dateGroupItem*
s:Font name,charset,family,b,i,strike,outline,shadow,condense,extend,color,sz,u,vertAlign,scheme*
s:Fonts font=Font*
s:FunctionGroups functionGroup*
s:GradientFill stop=GradientStop*
s:GradientStop color!
s:HeaderFooter oddHeader oddFooter evenHeader evenFooter firstHeader firstFooter
s:Hyperlinks hyperlink!*
s:IconSet cfvo=Cfvo!*
s:IgnoredErrors ignoredError!* extLst
s:IndexedColors rgbColor!*
s:MRUColors color!*
s:MergeCells mergeCell!*
s:NumFmts numFmt*
s:ObjectAnchor xdr:from=xdr:Marker! xdr:to=xdr:Marker!
s:OleObject objectPr=ObjectPr
s:OleObjects oleObject=OleObject!*
s:PageBreak brk*
s:PatternFill fgColor bgColor
s:PhoneticRun t!
s:PivotArea references=PivotAreaReferences extLst
s:PivotAreaReference x* extLst
s:PivotAreaReferences reference=PivotAreaReference!*
s:PivotCaches pivotCache!*
s:PivotSelection pivotArea=PivotArea!
s:ProtectedRange securityDescriptor*
s:ProtectedRanges protectedRange=ProtectedRange!*
s:RElt rPr=RPrElt t!
s:RPrElt rFont,charset,family,b,i,strike,outline,shadow,condense,extend,color,sz,u,vertAlign,scheme*
s:Row c=Cell* extLst
s:Rst t r=RElt* rPh=PhoneticRun* phoneticPr
s:Scenario inputCells!*
s:Scenarios scenario=Scenario!*
s:SheetData row=Row*
s:SheetPr tabColor outlinePr pageSetUpPr
s:SheetView pane selection* pivotSelection=PivotSelection* extLst
s:SheetViews sheetView=SheetView!* extLst
s:Sheets sheet!*
s:SmartTagTypes smartTagType*
s:SmartTags cellSmartTags=CellSmartTags!*
s:SortState sortCondition* extLst
s:Stylesheet numFmts=NumFmts fonts=Fonts fills=Fills borders=Borders cellStyleXfs=CellStyleXfs cellXfs=CellXfs cellStyles=CellStyles dxfs=Dxfs tableStyles=TableStyles colors=Colors extLst
s:Table autoFilter=AutoFilter sortState=SortState tableColumns=TableColumns! tableStyleInfo extLst
s:TableColumn calculatedColumnFormula totalsRowFormula xmlColumnPr=XmlColumnPr extLst
s:TableColumns tableColumn=TableColumn!*
s:TableParts tablePart*
s:TableStyle tableStyleElement*
s:TableStyles tableStyle=TableStyle*
s:WebPublishItems webPublishItem!*
s:WebPublishObjects webPublishObject!*
s:Workbook fileVersion fileSharing workbookPr workbookProtection bookViews=BookViews sheets=Sheets! functionGroups=FunctionGroups externalReferences=ExternalReferences definedNames=DefinedNames calcPr oleSize customWorkbookViews=CustomWorkbookViews pivotCaches=PivotCaches smartTagPr smartTagTypes=SmartTagTypes webPublishing fileRecoveryPr* webPublishObjects=WebPublishObjects extLst
s:Worksheet sheetPr=SheetPr dimension sheetViews=SheetViews sheetFormatPr cols=Cols* sheetData=SheetData! sheetCalcPr sheetProtection protectedRanges=ProtectedRanges scenarios=Scenarios autoFilter=AutoFilter sortState=SortState dataConsolidate=DataConsolidate customSheetViews=CustomSheetViews mergeCells=MergeCells phoneticPr conditionalFormatting=ConditionalFormatting* dataValidations=DataValidations hyperlinks=Hyperlinks printOptions pageMargins pageSetup headerFooter=HeaderFooter rowBreaks=PageBreak colBreaks=PageBreak customProperties=CustomProperties cellWatches=CellWatches ignoredErrors=IgnoredErrors smartTags=SmartTags drawing legacyDrawing legacyDrawingHF drawingHF picture oleObjects=OleObjects controls=Controls webPublishItems=WebPublishItems tableParts=TableParts extLst
s:Xf alignment protection extLst
`;
