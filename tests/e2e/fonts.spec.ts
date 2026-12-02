import {createHash} from 'node:crypto';
import {expect,test} from '@playwright/test';

test('las fuentes seleccionadas cambian los píxeles de la celda y el editor',async ({page})=>{
  const errors:string[]=[];
  page.on('pageerror',e=>errors.push(e.message));
  await page.goto('/');
  await expect(page.getByTestId('cell-editor')).toBeFocused();
  await page.keyboard.type('WiMi 123');
  await page.keyboard.press('Enter');
  await page.keyboard.press('ArrowUp');
  const rect=(await page.getByTestId('grid').boundingBox())!;
  const hashes=new Set<string>();
  for(const family of ['Carlito','Caladea','Cousine','Comic Neue']) {
    await page.getByLabel('Fuente',{exact:true}).selectOption(family);
    expect(await page.evaluate(()=> (window as any).__zcalc.styleAt(0,0).fontFamily ?? 'Calibri')).toBe(family);
    const screenshot=await page.screenshot({clip:{x:rect.x+51,y:rect.y+25,width:82,height:19}});
    hashes.add(createHash('sha256').update(screenshot).digest('hex'));
    await page.keyboard.press('F2');
    await expect(page.getByTestId('cell-editor')).toHaveCSS('font-family',new RegExp(family));
    await page.keyboard.press('Escape');
  }
  expect(hashes.size).toBe(4);
  expect(errors).toEqual([]);
});

test('Calibri, Cambria y Consolas tienen alternativas diferentes, cargadas también sin conexión',async ({page,context})=>{
  await page.goto('/');
  await expect(page.getByTestId('cell-editor')).toBeFocused();
  const measure=()=>page.evaluate(()=>{
    const ctx=document.createElement('canvas').getContext('2d')!;
    const stacks=['"Calibri", "Carlito", sans-serif','"Cambria", "Caladea", serif','"Consolas", "Cousine", monospace'];
    return stacks.map(stack=>{ctx.font=`16px ${stack}`;return ctx.measureText('WWW iii 12345').width;});
  });
  expect(new Set(await measure()).size).toBe(3);
  await page.evaluate(async()=>navigator.serviceWorker.ready);
  await page.reload();
  await expect.poll(()=>page.evaluate(()=>!!navigator.serviceWorker.controller)).toBe(true);
  await context.setOffline(true);
  await page.reload();
  await expect(page.getByTestId('cell-editor')).toBeFocused();
  const faces=await page.evaluate(()=>Array.from(document.fonts).map(f=>({family:f.family,status:f.status})));
  for(const family of ['Carlito','Caladea','Arimo','Tinos','Cousine','Comic Neue','Roboto','Gelasio']) {
    expect(faces.filter(f=>f.family.replace(/['"]/g,'')===family)).toHaveLength(4);
    expect(faces.filter(f=>f.family.replace(/['"]/g,'')===family).every(f=>f.status==='loaded')).toBe(true);
  }
  expect(new Set(await measure()).size).toBe(3);
  await page.getByLabel('Fuente',{exact:true}).selectOption('Cambria');
  await page.keyboard.type('Prueba');
  await expect(page.getByTestId('cell-editor')).toHaveCSS('font-family',/Cambria.*Caladea/);
});

test('la impresión espera las fuentes e incluye la alternativa de la celda',async ({page})=>{
  await page.goto('/');
  await expect(page.getByTestId('cell-editor')).toBeFocused();
  await page.getByLabel('Fuente',{exact:true}).selectOption('Cambria');
  await page.keyboard.type('Impresión');
  await page.keyboard.press('Enter');
  await page.evaluate(()=>{
    const observer=new MutationObserver(()=>{
      const frame=document.querySelector('iframe');
      if(!frame?.contentWindow) return;
      observer.disconnect();
      frame.contentWindow.print=()=>{
        const doc=frame.contentDocument!;
        (window as any).__printedFont={
          stack:frame.contentWindow!.getComputedStyle(doc.querySelector('td')!).fontFamily,
          loaded:Array.from(doc.fonts).some(f=>f.family.replace(/['"]/g,'')==='Caladea' && f.status==='loaded'),
        };
      };
    });
    observer.observe(document.body,{childList:true});
  });
  await page.keyboard.press('Control+p');
  await page.getByRole('button',{name:'Imprimir / Guardar PDF',exact:true}).click();
  await expect.poll(()=>page.evaluate(()=>(window as any).__printedFont)).toMatchObject({
    stack:expect.stringMatching(/Cambria.*Caladea/),loaded:true,
  });
});
