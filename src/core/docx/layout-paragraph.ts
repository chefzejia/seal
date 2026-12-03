import { childElementIndex, parseWordStyleIndex, resolveStyleChain } from './styles.js';
import { editableText, visibleOffsetBefore } from './visible-surgery.js';
import { xmlAttributes, xmlElements, type XmlElement } from './xml.js';

/** Effective paragraph geometry includes document defaults and per-attribute style inheritance. */
export function paragraphLayout(xml:string,stylesXml:string) {
  const nodes=xmlElements(xml),styleIndex=parseWordStyleIndex(stylesXml),styles=styleIndex.elements;
  const child=(list:readonly XmlElement[],parent:number,name:string)=>parent<0?-1:list.findIndex(node=>node.parent===parent&&node.name===name);
  const styleChild=(parent:number,name:string)=>childElementIndex(styles,styleIndex.children,parent,name);
  const attrs=(source:string,list:readonly XmlElement[],index:number)=>index<0?new Map<string,string>():xmlAttributes(source,list[index]);
  const properties=(index:number,name:string)=>{
    const result=new Map<string,string>(),merge=(source:string,list:readonly XmlElement[],parent:number,pick:(p:number,n:string)=>number)=>{for(const [key,value]of attrs(source,list,pick(parent,name)))result.set(key,value);};
    merge(stylesXml,styles,styleIndex.defaultPPrIndex,styleChild);
    const pPr=child(nodes,index,'w:pPr'),id=attrs(xml,nodes,child(nodes,pPr,'w:pStyle')).get('w:val');
    const defaultChain=resolveStyleChain(styleIndex,styleIndex.defaultStyleIdByType.get('paragraph'),'paragraph',{onCycle:'break'});
    const explicitChain=id?resolveStyleChain(styleIndex,id,'paragraph',{onCycle:'break'}):[];
    const seenIds=new Set(defaultChain.map(style=>style.id));
    const chain=[...defaultChain,...explicitChain.filter(style=>!seenIds.has(style.id))];
    for(const style of chain)merge(stylesXml,styles,style.pPrIndex,styleChild);merge(xml,nodes,pPr,(p,n)=>child(nodes,p,n));
    return {result,chain,pPr};
  };
  const font=(index:number)=>{
    const {chain,pPr}=properties(index,'w:ind'),values:number[]=[];
    const add=(source:string,list:readonly XmlElement[],parent:number,pick:(p:number,n:string)=>number)=>{const value=Number(attrs(source,list,pick(parent,'w:sz')).get('w:val'));if(value>0)values.push(value*10);};
    add(stylesXml,styles,styleIndex.defaultRPrIndex,styleChild);
    for(const style of chain)add(stylesXml,styles,style.rPrIndex,styleChild);add(xml,nodes,child(nodes,pPr,'w:rPr'),(p,n)=>child(nodes,p,n));
    for(const [i,node]of nodes.entries())if(node.name==='w:rPr'&&node.start>=nodes[index].start&&node.end<=nodes[index].end)add(xml,nodes,i,(p,n)=>child(nodes,p,n));
    return values.length?Math.max(...values):220;
  };
  const insets=(index:number)=>{
    const {result:ind}=properties(index,'w:ind'),size=font(index);
    const value=(twips:string[],chars:string[])=>Math.max(0,...twips.map(key=>Number(ind.get(`w:${key}`)??0)),...chars.map(key=>Number(ind.get(`w:${key}`)??0)*size/100));
    const left=value(['left','start'],['leftChars','startChars']),right=value(['right','end'],['rightChars','endChars']);
    const first=value(['firstLine'],['firstLineChars']),hanging=value(['hanging'],['hangingChars']);
    return {left:left+first,right,outside:left+first-hanging<0};
  };
  const spacing=(index:number)=>properties(index,'w:spacing').result;
  const flag=(index:number,name:string)=>{
    const {chain,pPr}=properties(index,name);
    let active=false;
    const apply=(source:string,list:readonly XmlElement[],parent:number,pick:(p:number,n:string)=>number)=>{
      const el=pick(parent,name);
      if(el<0)return;
      const val=attrs(source,list,el).get('w:val');
      active=val===undefined||!/^(?:0|false|off)$/i.test(val);
    };
    apply(stylesXml,styles,styleIndex.defaultPPrIndex,styleChild);
    for(const style of chain)apply(stylesXml,styles,style.pPrIndex,styleChild);
    apply(xml,nodes,pPr,(p,n)=>child(nodes,p,n));
    return active;
  };
  const keepNext=(index:number)=>flag(index,'w:keepNext');
  const pageBreakBefore=(index:number)=>flag(index,'w:pageBreakBefore');
  const measure=(index:number,width:number)=>{
    const text=editableText(xml.slice(nodes[index].start,nodes[index].end)),size=font(index),ind=insets(index),space=spacing(index);
    const line=Number(space.get('w:line')??240),rule=space.get('w:lineRule');
    const pitch=rule==='exact'?line:rule==='atLeast'?Math.max(line,size*1.2):Math.max(size*1.2,size*1.2*line/240);
    const lines=text.split('\n').reduce((sum,value)=>sum+(value.length?Math.max(1,Math.ceil(Array.from(value).length*size/Math.max(1,width-ind.left-ind.right))):0),0);
    const drawings=nodes.flatMap((node,i)=>node.name==='w:drawing'&&node.start>=nodes[index].start&&node.end<=nodes[index].end?[i]:[]);
    const seal=(drawing:number)=>nodes.some((node,i)=>node.name==='wp:docPr'&&node.start>=nodes[drawing].start&&node.end<=nodes[drawing].end&&/^Seal image \d+$/.test(attrs(xml,nodes,i).get('name')??''));
    const nativeHeight=drawings.filter(i=>!seal(i)).reduce((sum,drawing)=>{const extent=nodes.findIndex(node=>node.name==='wp:extent'&&node.start>=nodes[drawing].start&&node.end<=nodes[drawing].end);return sum+Number(attrs(xml,nodes,extent).get('cy')??0)/635;},0);
    const body=drawings.length?lines*pitch+nativeHeight+120:Math.max(1,lines)*pitch;
    return {height:body+Math.max(0,Number(space.get('w:before')??0))+Math.max(0,Number(space.get('w:after')??0)),images:drawings.filter(seal)};
  };
  const prefix=(index:number,position:number)=>{
    const paragraph=xml.slice(nodes[index].start,nodes[index].end);
    const text=editableText(paragraph).slice(0,visibleOffsetBefore(paragraph,position-nodes[index].start));
    return Array.from(text.split('\n').at(-1)?.replace(/\t/g,'    ')??'').length*font(index);
  };
  return {insets,spacing,keepNext,pageBreakBefore,measure,prefix};
}
