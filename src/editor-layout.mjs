export function androidTabletWindow({nativeTablet=false,screenWidth=0,screenHeight=0,width=0,height=0}={}){
  return nativeTablet||Math.min(screenWidth,screenHeight)>=600||width>=840&&height>=600;
}
export function androidEditorLayout({preference='auto',width,height,finePointer=false,keyboard=false,tablet=false}){
  if(width<320||height<200||preference==='touch')return 'touch';
  if(preference==='desktop'||tablet)return 'desktop';
  return width>=840&&height>=600&&(finePointer||keyboard)?'desktop':'touch';
}
