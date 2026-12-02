import { XMLBuilder, XMLParser } from 'fast-xml-parser';
import { cellName, parseRange } from '../engine/address';
import { formatNumber } from '../engine/format';
import { newRuleId } from '../engine/ids';
import type { ValidationOperator, ValidationRule } from '../engine/types';

const parser=new XMLParser({ignoreAttributes:false, removeNSPrefix:true, parseTagValue:false, trimValues:false});
const builder=new XMLBuilder({ignoreAttributes:false, suppressEmptyNode:true});
const block=/<(?:\w+:)?dataValidations\b[^>]*(?:\/>|>[\s\S]*?<\/(?:\w+:)?dataValidations>)/g;
const types=new Set(['list','whole','decimal','date','textLength']);
const truth=(v: unknown) => v==='1' || v==='true';
const numeric=/^[+-]?(?:\d+(?:\.\d*)?|\.\d+)(?:e[+-]?\d+)?$/i;

interface RuleXml {
  '@_type': string;
  '@_sqref': string;
  '@_operator'?: ValidationOperator;
  '@_allowBlank'?: string;
  '@_showDropDown'?: string;
  '@_showInputMessage'?: string;
  '@_errorStyle'?: string;
  '@_promptTitle'?: string;
  '@_prompt'?: string;
  '@_errorTitle'?: string;
  '@_error'?: string;
  formula1?: string;
  formula2?: string;
}

export const stripValidations = (xml: string): string => xml.replace(block,'');

export function readValidations(xml: string): ValidationRule[] {
  const out: ValidationRule[]=[];
  for(const match of xml.matchAll(block)) {
    const root=parser.parse(match[0]).dataValidations;
    const rules: RuleXml[]=root?.dataValidation === undefined ? [] : Array.isArray(root.dataValidation)?root.dataValidation:[root.dataValidation];
    for(const rule of rules) {
      if(!types.has(rule['@_type'])) continue;
      const type=rule['@_type'] as ValidationRule['type'];
      const operand=(v: unknown): string | undefined => {
        if(v===undefined) return undefined;
        const text=String(v);
        if(type==='date' && numeric.test(text)) return formatNumber(Number(text),'dd/mm/yyyy');
        return numeric.test(text) ? text : `=${text.replace(/^=/,'')}`;
      };
      const src=String(rule.formula1 ?? '');
      for(const ref of (rule['@_sqref'] ?? '').split(/\s+/)) {
        const range=parseRange(ref);
        if(!range) continue;
        out.push({
          id:newRuleId(),range,type,
          operator:type==='list'?undefined:rule['@_operator'] ?? 'between',
          value1:type==='list'?undefined:operand(rule.formula1),
          value2:type==='list'?undefined:operand(rule.formula2),
          list:type==='list'?(src.startsWith('"')?src.replace(/^"|"$/g,''):`=${src.replace(/^=/,'')}`):undefined,
          allowBlank:truth(rule['@_allowBlank']),
          // OOXML showDropDown=1 significa ocultar la flecha.
          showDropdown:!truth(rule['@_showDropDown']),
          inputTitle:rule['@_promptTitle'],
          inputMessage:truth(rule['@_showInputMessage'])?rule['@_prompt']:undefined,
          errorStyle:rule['@_errorStyle']==='warning' || rule['@_errorStyle']==='information'?rule['@_errorStyle']:'stop',
          errorTitle:rule['@_errorTitle'],errorMessage:rule['@_error'],
        });
      }
    }
  }
  return out;
}

function dateOperand(text: string): string {
  if(text.startsWith('=')) return text.slice(1);
  if(numeric.test(text)) return text;
  const m=/^(\d{1,2})\/(\d{1,2})\/(\d{4})$/.exec(text);
  if(!m) throw new Error(`Fecha inválida en validación: ${text}. Usá dd/mm/aaaa.`);
  return String(Date.UTC(Number(m[3]),Number(m[2])-1,Number(m[1]))/86_400_000+25569);
}

export function writeValidations(xml: string, rules: readonly ValidationRule[]): string {
  const dataValidation=rules.map(rule => {
    const operand=(text: string | undefined) => {
      const t=(text ?? '').trim();
      return rule.type==='date'?dateOperand(t):t.replace(/^=/,'');
    };
    let formula1:string;
    if(rule.type==='list') {
      const src=(rule.list ?? '').trim();
      formula1=src.startsWith('=')?src.slice(1):`"${src.split(/[,;]/).map(s=>s.trim()).filter(Boolean).join(',')}"`;
    } else formula1=operand(rule.value1);
    const r=rule.range;
    return {
      '@_type':rule.type,
      '@_sqref':`${cellName(r.r1,r.c1)}:${cellName(r.r2,r.c2)}`,
      '@_operator':rule.type==='list'?undefined:rule.operator ?? 'between',
      '@_allowBlank':rule.allowBlank?'1':'0',
      '@_showDropDown':rule.showDropdown?'0':'1',
      '@_showErrorMessage':'1',
      '@_showInputMessage':rule.inputMessage?'1':'0',
      '@_errorStyle':rule.errorStyle,'@_errorTitle':rule.errorTitle,'@_error':rule.errorMessage,
      '@_promptTitle':rule.inputTitle,'@_prompt':rule.inputMessage,
      formula1,
      ...(rule.type!=='list' && ['between','notBetween'].includes(rule.operator ?? 'between') ? {formula2:operand(rule.value2)} : {}),
    };
  });
  const clean=stripValidations(xml);
  if(!rules.length) return clean;
  const replacement=builder.build({dataValidations:{'@_count':rules.length,dataValidation}});
  // Orden de elementos de CT_Worksheet: después de conditionalFormatting y antes de hyperlinks/pageMargins.
  const next=/<(?:hyperlinks|printOptions|pageMargins|pageSetup|headerFooter|rowBreaks|colBreaks|customProperties|cellWatches|ignoredErrors|smartTags|drawing|legacyDrawing|picture|oleObjects|controls|webPublishItems|tableParts|extLst)\b/;
  const match=clean.match(next);
  const index=match?.index ?? clean.lastIndexOf('</worksheet>');
  if(index<0) throw new Error('Hoja XML sin cierre.');
  return clean.slice(0,index)+replacement+clean.slice(index);
}
