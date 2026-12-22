// What each element of a slide, a layout, a master, a theme or a sheet's drawing holds, in the order its schema fixes
// (ECMA-376 Part 4, the transitional schemas), written out from the schemas: a line a type, or for several that hold the
// same, under the prefix of its namespace. A place in the order is one name or the names of which one stands there, each
// after its type where what it holds is told too; "!" follows a place that is never empty, "*" one that takes any number.
export const DRAWN_MODELS = `
a:AdjustHandleList ahXY=XYAdjustHandle|ahPolar=PolarAdjustHandle*
a:AlphaInverseEffect,FontReference,SolidColorFillProperties,StyleMatrixReference scrgbClr=ScRgbColor|srgbClr=SRgbColor|hslClr=HslColor|sysClr=SystemColor|schemeClr=SchemeColor|prstClr=PresetColor
a:AlphaModulateEffect,BlendEffect cont=EffectContainer!
a:AnimationElementChoice dgm,chart!
a:AnimationGraphicalObjectBuildProperties bldDgm,bldChart!
a:AudioCD st! end! extLst
a:AudioFile,ColorMapping,ConnectorLocking,GraphicalObjectFrameLocking,GroupLocking,PictureLocking,QuickTimeFile,ShapeLocking,TableCol,VideoFile extLst
a:Backdrop anchor! norm! up! extLst
a:BackgroundFillStyleList,FillStyleList noFill,grpFill|solidFill=SolidColorFillProperties|gradFill=GradientFillProperties|blipFill=BlipFillProperties|pattFill=PatternFillProperties!*
a:BaseStyles clrScheme=ColorScheme! fontScheme=FontScheme! fmtScheme=StyleMatrix! extLst
a:Blip alphaBiLevel,alphaCeiling,alphaFloor,alphaModFix,alphaRepl,biLevel,blur,grayscl,hsl,lum,tint|alphaInv=AlphaInverseEffect|alphaMod=AlphaModulateEffect|clrChange=ColorChangeEffect|clrRepl=ColorReplaceEffect|duotone=DuotoneEffect|fillOverlay=FillOverlayEffect* extLst
a:BlipFillProperties blip=Blip srcRect tile|stretch=StretchInfoProperties
a:Camera,LightRig rot
a:Cell3D bevel! lightRig=LightRig extLst
a:Color,ColorReplaceEffect,CustomColor,GlowEffect,GradientStop,InnerShadowEffect,OuterShadowEffect,PresetShadowEffect scrgbClr=ScRgbColor|srgbClr=SRgbColor|hslClr=HslColor|sysClr=SystemColor|schemeClr=SchemeColor|prstClr=PresetColor!
a:ColorChangeEffect clrFrom=Color! clrTo=Color!
a:ColorMappingOverride masterClrMapping|overrideClrMapping=ColorMapping!
a:ColorScheme dk1=Color! lt1=Color! dk2=Color! lt2=Color! accent1=Color! accent2=Color! accent3=Color! accent4=Color! accent5=Color! accent6=Color! hlink=Color! folHlink=Color! extLst
a:ColorSchemeAndMapping clrScheme=ColorScheme! clrMap=ColorMapping
a:ColorSchemeList extraClrScheme=ColorSchemeAndMapping*
a:ConnectionSite,PolarAdjustHandle,XYAdjustHandle pos!
a:ConnectionSiteList cxn=ConnectionSite*
a:CustomColorList custClr=CustomColor*
a:CustomGeometry2D avLst=GeomGuideList gdLst=GeomGuideList ahLst=AdjustHandleList cxnLst=ConnectionSiteList rect pathLst=Path2DList!
a:DashStopList ds*
a:DefaultShapeDefinition spPr=ShapeProperties! bodyPr=TextBodyProperties! lstStyle=TextListStyle! style=ShapeStyle extLst
a:DuotoneEffect scrgbClr=ScRgbColor|srgbClr=SRgbColor|hslClr=HslColor|sysClr=SystemColor|schemeClr=SchemeColor|prstClr=PresetColor!*
a:EffectContainer cont=EffectContainer|effect,alphaBiLevel,alphaCeiling,alphaFloor,alphaModFix,alphaOutset,alphaRepl,biLevel,blur,grayscl,hsl,lum,reflection,relOff,softEdge,tint,xfrm|alphaInv=AlphaInverseEffect|alphaMod=AlphaModulateEffect|blend=BlendEffect|clrChange=ColorChangeEffect|clrRepl=ColorReplaceEffect|duotone=DuotoneEffect|fill=FillEffect|fillOverlay=FillOverlayEffect|glow=GlowEffect|innerShdw=InnerShadowEffect|outerShdw=OuterShadowEffect|prstShdw=PresetShadowEffect*
a:EffectList blur fillOverlay=FillOverlayEffect glow=GlowEffect innerShdw=InnerShadowEffect outerShdw=OuterShadowEffect prstShdw=PresetShadowEffect reflection softEdge
a:EffectProperties effectLst=EffectList|effectDag=EffectContainer!
a:EffectStyleItem effectLst=EffectList|effectDag=EffectContainer! scene3d=Scene3D sp3d=Shape3D
a:EffectStyleList effectStyle=EffectStyleItem!*
a:FillEffect,FillOverlayEffect,FillProperties,TextUnderlineFillGroupWrapper noFill,grpFill|solidFill=SolidColorFillProperties|gradFill=GradientFillProperties|blipFill=BlipFillProperties|pattFill=PatternFillProperties!
a:FontCollection latin! ea! cs! font* extLst
a:FontScheme majorFont=FontCollection! minorFont=FontCollection! extLst
a:GeomGuideList gd*
a:GradientFillProperties gsLst=GradientStopList lin|path=PathShadeProperties tileRect
a:GradientStopList gs=GradientStop!*
a:GraphicalObject graphicData=GraphicalObjectData!
a:GraphicalObjectData any*
a:GroupShapeProperties xfrm=GroupTransform2D noFill,grpFill|solidFill=SolidColorFillProperties|gradFill=GradientFillProperties|blipFill=BlipFillProperties|pattFill=PatternFillProperties effectLst=EffectList|effectDag=EffectContainer scene3d=Scene3D extLst
a:GroupTransform2D off ext chOff chExt
a:Headers header*
a:HslColor,PresetColor,SRgbColor,ScRgbColor,SchemeColor,SystemColor tint,shade,comp,inv,gray,alpha,alphaOff,alphaMod,hue,hueOff,hueMod,sat,satOff,satMod,lum,lumOff,lumMod,red,redOff,redMod,green,greenOff,greenMod,blue,blueOff,blueMod,gamma,invGamma*
a:Hyperlink snd extLst
a:LineProperties noFill|solidFill=SolidColorFillProperties|gradFill=GradientFillProperties|pattFill=PatternFillProperties prstDash|custDash=DashStopList round,bevel,miter headEnd tailEnd extLst
a:LineStyleList ln=LineProperties!*
a:NonVisualConnectorProperties cxnSpLocks=ConnectorLocking stCxn endCxn extLst
a:NonVisualDrawingProps hlinkClick=Hyperlink hlinkHover=Hyperlink extLst
a:NonVisualDrawingShapeProps spLocks=ShapeLocking extLst
a:NonVisualGraphicFrameProperties graphicFrameLocks=GraphicalObjectFrameLocking extLst
a:NonVisualGroupDrawingShapeProps grpSpLocks=GroupLocking extLst
a:NonVisualPictureProperties picLocks=PictureLocking extLst
a:ObjectStyleDefaults spDef=DefaultShapeDefinition lnDef=DefaultShapeDefinition txDef=DefaultShapeDefinition extLst
a:OfficeStyleSheet themeElements=BaseStyles! objectDefaults=ObjectStyleDefaults extraClrSchemeLst=ColorSchemeList custClrLst=CustomColorList extLst
a:Path2D close,arcTo|moveTo=Path2DMoveTo|lnTo=Path2DLineTo|quadBezTo=Path2DQuadBezierTo|cubicBezTo=Path2DCubicBezierTo*
a:Path2DCubicBezierTo,Path2DQuadBezierTo pt!*
a:Path2DLineTo,Path2DMoveTo pt!
a:Path2DList path=Path2D*
a:PathShadeProperties fillToRect
a:PatternFillProperties fgClr=Color bgClr=Color
a:PresetGeometry2D,PresetTextShape avLst=GeomGuideList
a:RegularTextRun rPr=TextCharacterProperties t!
a:Scene3D camera=Camera! lightRig=LightRig! backdrop=Backdrop extLst
a:Shape3D bevelT bevelB extrusionClr=Color contourClr=Color extLst
a:ShapeProperties xfrm=Transform2D custGeom=CustomGeometry2D|prstGeom=PresetGeometry2D noFill,grpFill|solidFill=SolidColorFillProperties|gradFill=GradientFillProperties|blipFill=BlipFillProperties|pattFill=PatternFillProperties ln=LineProperties effectLst=EffectList|effectDag=EffectContainer scene3d=Scene3D sp3d=Shape3D extLst
a:ShapeStyle lnRef=StyleMatrixReference! fillRef=StyleMatrixReference! effectRef=StyleMatrixReference! fontRef=FontReference!
a:StretchInfoProperties fillRect
a:StyleMatrix fillStyleLst=FillStyleList! lnStyleLst=LineStyleList! effectStyleLst=EffectStyleList! bgFillStyleLst=BackgroundFillStyleList!
a:Table tblPr=TableProperties tblGrid=TableGrid! tr=TableRow*
a:TableBackgroundStyle fill=FillProperties|fillRef=StyleMatrixReference effect=EffectProperties|effectRef=StyleMatrixReference
a:TableCell txBody=TextBody tcPr=TableCellProperties extLst
a:TableCellBorderStyle left=ThemeableLineStyle right=ThemeableLineStyle top=ThemeableLineStyle bottom=ThemeableLineStyle insideH=ThemeableLineStyle insideV=ThemeableLineStyle tl2br=ThemeableLineStyle tr2bl=ThemeableLineStyle extLst
a:TableCellProperties lnL=LineProperties lnR=LineProperties lnT=LineProperties lnB=LineProperties lnTlToBr=LineProperties lnBlToTr=LineProperties cell3D=Cell3D noFill,grpFill|solidFill=SolidColorFillProperties|gradFill=GradientFillProperties|blipFill=BlipFillProperties|pattFill=PatternFillProperties headers=Headers extLst
a:TableGrid gridCol=TableCol*
a:TablePartStyle tcTxStyle=TableStyleTextStyle tcStyle=TableStyleCellStyle
a:TableProperties noFill,grpFill|solidFill=SolidColorFillProperties|gradFill=GradientFillProperties|blipFill=BlipFillProperties|pattFill=PatternFillProperties effectLst=EffectList|effectDag=EffectContainer tableStyle=TableStyle|tableStyleId extLst
a:TableRow tc=TableCell* extLst
a:TableStyle tblBg=TableBackgroundStyle wholeTbl=TablePartStyle band1H=TablePartStyle band2H=TablePartStyle band1V=TablePartStyle band2V=TablePartStyle lastCol=TablePartStyle firstCol=TablePartStyle lastRow=TablePartStyle seCell=TablePartStyle swCell=TablePartStyle firstRow=TablePartStyle neCell=TablePartStyle nwCell=TablePartStyle extLst
a:TableStyleCellStyle tcBdr=TableCellBorderStyle fill=FillProperties|fillRef=StyleMatrixReference cell3D=Cell3D
a:TableStyleTextStyle font=FontCollection|fontRef=FontReference scrgbClr=ScRgbColor|srgbClr=SRgbColor|hslClr=HslColor|sysClr=SystemColor|schemeClr=SchemeColor|prstClr=PresetColor extLst
a:TextBlipBullet blip=Blip!
a:TextBody bodyPr=TextBodyProperties! lstStyle=TextListStyle p=TextParagraph!*
a:TextBodyProperties prstTxWarp=PresetTextShape noAutofit,normAutofit,spAutoFit scene3d=Scene3D sp3d=Shape3D|flatTx extLst
a:TextCharacterProperties ln=LineProperties noFill,grpFill|solidFill=SolidColorFillProperties|gradFill=GradientFillProperties|blipFill=BlipFillProperties|pattFill=PatternFillProperties effectLst=EffectList|effectDag=EffectContainer highlight=Color uLnTx|uLn=LineProperties uFillTx|uFill=TextUnderlineFillGroupWrapper latin ea cs sym hlinkClick=Hyperlink hlinkMouseOver=Hyperlink rtl extLst
a:TextField rPr=TextCharacterProperties pPr=TextParagraphProperties t
a:TextLineBreak rPr=TextCharacterProperties
a:TextListStyle defPPr=TextParagraphProperties lvl1pPr=TextParagraphProperties lvl2pPr=TextParagraphProperties lvl3pPr=TextParagraphProperties lvl4pPr=TextParagraphProperties lvl5pPr=TextParagraphProperties lvl6pPr=TextParagraphProperties lvl7pPr=TextParagraphProperties lvl8pPr=TextParagraphProperties lvl9pPr=TextParagraphProperties extLst
a:TextParagraph pPr=TextParagraphProperties r=RegularTextRun|br=TextLineBreak|fld=TextField* endParaRPr=TextCharacterProperties
a:TextParagraphProperties lnSpc=TextSpacing spcBef=TextSpacing spcAft=TextSpacing buClrTx|buClr=Color buSzTx,buSzPct,buSzPts buFontTx,buFont buNone,buAutoNum,buChar|buBlip=TextBlipBullet tabLst=TextTabStopList defRPr=TextCharacterProperties extLst
a:TextSpacing spcPct,spcPts!
a:TextTabStopList tab*
a:ThemeableLineStyle ln=LineProperties|lnRef=StyleMatrixReference!
a:Transform2D off ext
p:ApplicationNonVisualDrawingProps ph=Placeholder a:audioCd=a:AudioCD|a:wavAudioFile|a:audioFile=a:AudioFile|a:videoFile=a:VideoFile|a:quickTimeFile=a:QuickTimeFile custDataLst=CustomerDataList extLst
p:Background bgPr=BackgroundProperties|bgRef=a:StyleMatrixReference!
p:BackgroundProperties a:noFill,a:grpFill|a:solidFill=a:SolidColorFillProperties|a:gradFill=a:GradientFillProperties|a:blipFill=a:BlipFillProperties|a:pattFill=a:PatternFillProperties! a:effectLst=a:EffectList|a:effectDag=a:EffectContainer extLst
p:BuildList bldP=TLBuildParagraph|bldDgm,bldOleChart|bldGraphic=TLGraphicalObjectBuild!*
p:HeaderFooter,Placeholder,SlideLayoutIdListEntry extLst
p:CommonSlideData bg=Background spTree=GroupShape! custDataLst=CustomerDataList controls=ControlList extLst
p:Connector nvCxnSpPr=ConnectorNonVisual! spPr=a:ShapeProperties! style=a:ShapeStyle extLst
p:ConnectorNonVisual cNvPr=a:NonVisualDrawingProps! cNvCxnSpPr=a:NonVisualConnectorProperties! nvPr=ApplicationNonVisualDrawingProps!
p:Control extLst pic=Picture
p:ControlList control=Control*
p:CustomerDataList custData* tags
p:GraphicalObjectFrame nvGraphicFramePr=GraphicalObjectFrameNonVisual! xfrm=a:Transform2D! a:graphic=a:GraphicalObject! extLst
p:GraphicalObjectFrameNonVisual cNvPr=a:NonVisualDrawingProps! cNvGraphicFramePr=a:NonVisualGraphicFrameProperties! nvPr=ApplicationNonVisualDrawingProps!
p:GroupShape nvGrpSpPr=GroupShapeNonVisual! grpSpPr=a:GroupShapeProperties! sp=Shape|grpSp=GroupShape|graphicFrame=GraphicalObjectFrame|cxnSp=Connector|pic=Picture|contentPart* extLst
p:GroupShapeNonVisual cNvPr=a:NonVisualDrawingProps! cNvGrpSpPr=a:NonVisualGroupDrawingShapeProps! nvPr=ApplicationNonVisualDrawingProps!
p:NotesMaster cSld=CommonSlideData! clrMap=a:ColorMapping! hf=HeaderFooter notesStyle=a:TextListStyle extLst
p:NotesSlide cSld=CommonSlideData! clrMapOvr=a:ColorMappingOverride extLst
p:Picture nvPicPr=PictureNonVisual! blipFill=a:BlipFillProperties! spPr=a:ShapeProperties! style=a:ShapeStyle extLst
p:PictureNonVisual cNvPr=a:NonVisualDrawingProps! cNvPicPr=a:NonVisualPictureProperties! nvPr=ApplicationNonVisualDrawingProps!
p:Shape nvSpPr=ShapeNonVisual! spPr=a:ShapeProperties! style=a:ShapeStyle txBody=a:TextBody extLst
p:ShapeNonVisual cNvPr=a:NonVisualDrawingProps! cNvSpPr=a:NonVisualDrawingShapeProps! nvPr=ApplicationNonVisualDrawingProps!
p:Slide cSld=CommonSlideData! clrMapOvr=a:ColorMappingOverride transition=SlideTransition timing=SlideTiming extLst
p:SlideLayout cSld=CommonSlideData! clrMapOvr=a:ColorMappingOverride transition=SlideTransition timing=SlideTiming hf=HeaderFooter extLst
p:SlideLayoutIdList sldLayoutId=SlideLayoutIdListEntry*
p:SlideMaster cSld=CommonSlideData! clrMap=a:ColorMapping! sldLayoutIdLst=SlideLayoutIdList transition=SlideTransition timing=SlideTiming hf=HeaderFooter txStyles=SlideMasterTextStyles extLst
p:SlideMasterTextStyles titleStyle=a:TextListStyle bodyStyle=a:TextListStyle otherStyle=a:TextListStyle extLst
p:SlideTiming tnLst=TimeNodeList bldLst=BuildList extLst
p:SlideTransition blinds,checker,circle,dissolve,comb,cover,cut,diamond,fade,newsflash,plus,pull,push,random,randomBar,split,strips,wedge,wheel,wipe,zoom sndAc=TransitionSoundAction extLst
p:TLAnimVariant boolVal,intVal,fltVal,strVal|clrVal=a:Color!
p:TLAnimateBehavior cBhvr=TLCommonBehaviorData! tavLst=TLTimeAnimateValueList
p:TLAnimateColorBehavior cBhvr=TLCommonBehaviorData! by=TLByAnimateColorTransform from=a:Color to=a:Color
p:TLAnimateEffectBehavior cBhvr=TLCommonBehaviorData! progress=TLAnimVariant
p:TLAnimateMotionBehavior cBhvr=TLCommonBehaviorData! by from to rCtr
p:TLAnimateRotationBehavior,TLCommandBehavior cBhvr=TLCommonBehaviorData!
p:TLAnimateScaleBehavior cBhvr=TLCommonBehaviorData! by from to
p:TLBehaviorAttributeNameList attrName!*
p:TLBuildParagraph tmplLst=TLTemplateList
p:TLByAnimateColorTransform rgb,hsl!
p:TLCommonBehaviorData cTn=TLCommonTimeNodeData! tgtEl=TLTimeTargetElement! attrNameLst=TLBehaviorAttributeNameList
p:TLCommonMediaNodeData cTn=TLCommonTimeNodeData! tgtEl=TLTimeTargetElement!
p:TLCommonTimeNodeData stCondLst=TLTimeConditionList endCondLst=TLTimeConditionList endSync=TLTimeCondition iterate=TLIterateData childTnLst=TimeNodeList subTnLst=TimeNodeList
p:TLGraphicalObjectBuild bldAsOne|bldSub=a:AnimationGraphicalObjectBuildProperties!
p:TLIterateData tmAbs,tmPct!
p:TLMediaNodeAudio,TLMediaNodeVideo cMediaNode=TLCommonMediaNodeData!
p:TLSetBehavior cBhvr=TLCommonBehaviorData! to=TLAnimVariant
p:TLShapeTargetElement bg,subSp,oleChartEl|txEl=TLTextTargetElement|graphicEl=a:AnimationElementChoice
p:TLTemplate tnLst=TimeNodeList!
p:TLTemplateList tmpl=TLTemplate*
p:TLTextTargetElement charRg,pRg
p:TLTimeAnimateValue val=TLAnimVariant
p:TLTimeAnimateValueList tav=TLTimeAnimateValue*
p:TLTimeCondition tgtEl=TLTimeTargetElement|tn,rtn
p:TLTimeConditionList cond=TLTimeCondition!*
p:TLTimeNodeExclusive,TLTimeNodeParallel cTn=TLCommonTimeNodeData!
p:TLTimeNodeSequence cTn=TLCommonTimeNodeData! prevCondLst=TLTimeConditionList nextCondLst=TLTimeConditionList
p:TLTimeTargetElement sldTgt,sndTgt,inkTgt|spTgt=TLShapeTargetElement!
p:TimeNodeList par=TLTimeNodeParallel|seq=TLTimeNodeSequence|excl=TLTimeNodeExclusive|anim=TLAnimateBehavior|animClr=TLAnimateColorBehavior|animEffect=TLAnimateEffectBehavior|animMotion=TLAnimateMotionBehavior|animRot=TLAnimateRotationBehavior|animScale=TLAnimateScaleBehavior|cmd=TLCommandBehavior|set=TLSetBehavior|audio=TLMediaNodeAudio|video=TLMediaNodeVideo!*
p:TransitionSoundAction stSnd=TransitionStartSoundAction|endSnd!
p:TransitionStartSoundAction snd!
xdr:AbsoluteAnchor pos! ext! sp=Shape|grpSp=GroupShape|graphicFrame=GraphicalObjectFrame|cxnSp=Connector|pic=Picture|contentPart! clientData!
xdr:Connector nvCxnSpPr=ConnectorNonVisual! spPr=a:ShapeProperties! style=a:ShapeStyle
xdr:ConnectorNonVisual cNvPr=a:NonVisualDrawingProps! cNvCxnSpPr=a:NonVisualConnectorProperties!
xdr:Drawing twoCellAnchor=TwoCellAnchor|oneCellAnchor=OneCellAnchor|absoluteAnchor=AbsoluteAnchor*
xdr:GraphicalObjectFrame nvGraphicFramePr=GraphicalObjectFrameNonVisual! xfrm=a:Transform2D! a:graphic=a:GraphicalObject!
xdr:GraphicalObjectFrameNonVisual cNvPr=a:NonVisualDrawingProps! cNvGraphicFramePr=a:NonVisualGraphicFrameProperties!
xdr:GroupShape nvGrpSpPr=GroupShapeNonVisual! grpSpPr=a:GroupShapeProperties! sp=Shape|grpSp=GroupShape|graphicFrame=GraphicalObjectFrame|cxnSp=Connector|pic=Picture*
xdr:GroupShapeNonVisual cNvPr=a:NonVisualDrawingProps! cNvGrpSpPr=a:NonVisualGroupDrawingShapeProps!
xdr:Marker col! colOff! row! rowOff!
xdr:OneCellAnchor from=Marker! ext! sp=Shape|grpSp=GroupShape|graphicFrame=GraphicalObjectFrame|cxnSp=Connector|pic=Picture|contentPart! clientData!
xdr:Picture nvPicPr=PictureNonVisual! blipFill=a:BlipFillProperties! spPr=a:ShapeProperties! style=a:ShapeStyle
xdr:PictureNonVisual cNvPr=a:NonVisualDrawingProps! cNvPicPr=a:NonVisualPictureProperties!
xdr:Shape nvSpPr=ShapeNonVisual! spPr=a:ShapeProperties! style=a:ShapeStyle txBody=a:TextBody
xdr:ShapeNonVisual cNvPr=a:NonVisualDrawingProps! cNvSpPr=a:NonVisualDrawingShapeProps!
xdr:TwoCellAnchor from=Marker! to=Marker! sp=Shape|grpSp=GroupShape|graphicFrame=GraphicalObjectFrame|cxnSp=Connector|pic=Picture|contentPart! clientData!
`;
