// Firma: FRANCO LARA | Create date: 08/12/2026 | Muestra unidad y precio sin IGV en la ayuda de materiales y compacta su botón de selección. Presenta el precio en soles con el simbolo S/. Reordena y renumera las partidas al arrastrar o usar las flechas.
// Firma: FRANCO LARA | Create date: 03/12/2026 | Sugiere la zona de la tienda. Adapta las partidas al formato elegido y habilita la unidad manual del formato Anterior. Bloquea el número de necesidad y muestra la abreviatura de la unidad elegida.
// Firma: FRANCO LARA | Create date: 02/12/2026 | Carga la posicion al seleccionar un material y muestra separadores de miles. Conserva el firmante y su cargo al actualizar datos sugeridos.
// Firma: FRANCO LARA - 10/11/2026 | Precarga la tarifa del material y el código SAP del cliente.
// Firma: FRANCO LARA - 06/11/2026 | Tarifa del material disponible sin cliente; iconos compactos con ayudas accesibles. Selección del nombre del tipo de servicio y títulos SAP; sin aviso al completar cantidades ni confirmación de moneda.
// Firma: FRANCO LARA - 03/11/2026 | Presupuestos MVC: ayudas, partidas, previsualización y revalorización explícita.
// Firma: FRANCO LARA - 05/11/2026 | Direcciones al seleccionar cliente/tienda y ayudas de zona/especialidad. Búsquedas por fila, unidad del material, tarifa filtrada y conversión neta con edición del precio.
import {setDialog} from './hyt-ui.js';

const form=document.querySelector('[data-budget-form]');
if(form){
    const editable=form.dataset.readOnly!=='true';
    const format=form.querySelector('[data-budget-format]');
    const body=form.querySelector('[data-budget-lines]');
    const dialog=document.querySelector('#budget-lookup');
    const feedback=form.querySelector('[data-default-status]');
    const calculation=form.querySelector('[data-calculation-status]');
    const query=dialog.querySelector('[data-budget-search]');
    const lookupBody=dialog.querySelector('[data-budget-lookup-body]');
    const lookupStatus=dialog.querySelector('[data-budget-lookup-status]');
    const previous=dialog.querySelector('[data-budget-prev]'),next=dialog.querySelector('[data-budget-next]');
    const prices=new WeakMap();
    let lookupMode='',reference=null,rowTarget=null,page=1,busy=false,lookupRequest=0,calculationRequest=0,timer,metadataRequest=0,sapPending=false;
    const header=name=>form.querySelector(`[name="Draft.Revision[${name}]"]`);
    const field=(row,name)=>row.querySelector(`[name$=".${name}"]`);
    const number=value=>value===null||value===undefined?'Pendiente':new Intl.NumberFormat('es-PE',{minimumFractionDigits:2,maximumFractionDigits:2}).format(value);
    const positionFormat = new Intl.NumberFormat('en-US', { maximumFractionDigits: 0 });
    function showPosition(row) {
        const raw = field(row, 'Posicion').value;
        const display = row.querySelector('[data-line-position]');
        display.value = /^[+-]?\d+$/.test(raw) ? positionFormat.format(Number(raw)) : raw;
        display.title = display.value;
    }
    function renumber(){
        const rows = [...body.rows];
        rows.forEach((row,index)=>{
            row.querySelector('[data-line-number]').textContent=String(index+1);
            if (editable) {
                const up = row.querySelector('[data-line-move="up"]');
                const down = row.querySelector('[data-line-move="down"]');
                up.setAttribute('aria-disabled', String(index === 0));
                down.setAttribute('aria-disabled', String(index === rows.length - 1));
                up.setAttribute('aria-label', 'Subir ítem ' + (index + 1));
                down.setAttribute('aria-label', 'Bajar ítem ' + (index + 1));
            }
            row.querySelectorAll('[name]').forEach(input=>input.name=input.name.replace(/Draft\.Partidas\[(?:\d+|__index__)\]/,`Draft.Partidas[${index}]`));
            row.querySelectorAll('[id]').forEach(input=>input.id=input.id.replace(/budget-line-(?:\d+|__index__)-/,`budget-line-${index}-`));
            row.querySelectorAll('[for]').forEach(label=>label.htmlFor=label.htmlFor.replace(/budget-line-(?:\d+|__index__)-/,`budget-line-${index}-`));
        });
        form.querySelector('[data-empty-lines]').hidden=body.children.length>0;
    }
    function moveLine(row, before) {
        if (before === row || before === row.nextElementSibling) return;
        const previousNumber = row.rowIndex;
        body.insertBefore(row, before);
        calculationRequest++;
        renumber();
        form.querySelector('[data-budget-order-status]').textContent =
            `Ítem ${previousNumber} movido a la posición ${row.rowIndex}.`;
        schedule();
    }

    function sync(row){
        field(row,'OrigenPrecio').value='MANUAL';field(row,'CodigoTipoIGVOrigen').value='SIN_IGV';field(row,'PrecioManual').readOnly=false;
        field(row,'MotivoPrecioManual').value='Precio neto del detalle del presupuesto';
        if(!prices.has(row))prices.set(row,new Map([[field(row,'CodigoMonedaOrigen').value,field(row,'PrecioManual').value]]));
    }
    function netPrice(item){const value=item.price;if(value===null||value===undefined)return '';const rate=Number(form.dataset.taxRate);if(item.taxTreatment==='CON_IGV'&&(!form.dataset.taxRate||!Number.isFinite(rate)))throw new Error('Selecciona una fecha con IGV vigente.');return (Math.round((Number(value)/(item.taxTreatment==='CON_IGV'?1+rate:1)+Number.EPSILON)*100)/100).toFixed(2);}
    function applyTariff(row,item){
        for(const [name,value]of Object.entries({OrigenPrecio:'MANUAL',PartidaTarifarioId:item.tariffLineId,MaterialId:item.materialId,CodigoInterno:item.internalCode,Posicion:item.position,CodigoMaterialSAP:item.sapCode,Descripcion:item.description,Unidad:item.unit,PrecioManual:netPrice(item),CodigoMonedaOrigen:item.currency,CodigoTipoIGVOrigen:'SIN_IGV',ZonasTexto:item.zones,MotivoPrecioManual:'Precio neto del detalle del presupuesto'}))field(row,name).value=value??'';
        if(!field(row,'TipoServicio').value)field(row,'TipoServicio').value=item.serviceType??'';field(row,'TipoServicio').title=field(row,'TipoServicio').value;
        if(!field(row,'NumeroNecesidad').value)field(row,'NumeroNecesidad').value=item.needNumber??'';
        showPosition(row);
        field(row,'CodigoMaterialSAP').title=field(row,'CodigoMaterialSAP').value;row.querySelector('[data-line-material-code]').textContent=item.internalCode;
        sync(row);prices.set(row,new Map([[item.currency,field(row,'PrecioManual').value]]));
    }
    async function tariffFor(materialId,currency,tariffLineId){
        const params=new URLSearchParams({clientId:form.querySelector('[name="Draft.ClienteId"]').value||'0',date:header('FechaEmision').value,currency,materialId});
        if(tariffLineId)params.set('tariffLineId',tariffLineId);
        const response=await fetch('/Presupuestos/Tarifario?'+params,{headers:{Accept:'application/json'}});
        if(!response.ok)throw new Error();
        return (await response.json()).rows[0];
    }
    async function material(row,item){
        const selected=String(item.id);
        const currency=header('CodigoMoneda').value;
        for(const [name,value] of Object.entries({MaterialId:selected,PartidaTarifarioId:'',PrecioManual:'',Unidad:'',CodigoInterno:item.code,Descripcion:item.description,CodigoMaterialSAP:'',Posicion:'',ZonasTexto:''}))field(row,name).value=value;
        showPosition(row);
        row.querySelector('[data-line-material-code]').textContent=item.code;
        const selection=new Map();
        prices.set(row,selection);
        try{
            const response=await fetch('/Maestros/materiales/'+encodeURIComponent(selected)+'/Predeterminados',{headers:{Accept:'application/json'}});
            if(!response.ok)throw new Error();
            const data=await response.json();
            if(prices.get(row)!==selection||!row.isConnected)return;
            field(row,'Unidad').value=data.fields.UnidadCodigo??'';
            field(row,'Posicion').value=data.fields.Posicion??'';
            showPosition(row);
            field(row,'CodigoMaterialSAP').value=data.fields.CodigoMaterialSAP??'';
            field(row,'CodigoMaterialSAP').title=field(row,'CodigoMaterialSAP').value;
        }catch{
            if(prices.get(row)===selection)feedback.textContent='No se pudieron cargar los datos del material. Vuelve a seleccionarlo.';
        }
        if(prices.get(row)===selection&&header('CodigoMoneda').value===currency&&row.isConnected)await refreshPrice(row,currency,true);
        schedule();
    }
    async function refreshPrice(row,currency,selecting=false){
        const tariff=field(row,'PartidaTarifarioId').value,materialId=field(row,'MaterialId').value;
        const selection=prices.get(row);
        if(!selecting)field(row,'PrecioManual').value=selection.get(currency)??'';
        if(!materialId||field(row,'PrecioManual').value!=='')return;
        const current=()=>row.isConnected&&prices.get(row)===selection&&header('CodigoMoneda').value===currency&&field(row,'PrecioManual').value==='';
        try{
            const item=await tariffFor(materialId,currency,tariff);
            if(!current())return;
            if(item&&selecting)applyTariff(row,item);
            else if(item){
                field(row,'PrecioManual').value=netPrice(item);
                field(row,'PartidaTarifarioId').value=item.tariffLineId;
                selection.set(currency,field(row,'PrecioManual').value);
            }
            if(!item||item.price===null)feedback.textContent='El material no tiene precio en la moneda elegida. Registra el importe.';
        }catch{
            if(current())feedback.textContent='No se pudo cargar el precio. Vuelve a seleccionar el material o registra el importe.';
        }
        schedule();
    }
    function showUnitLabel(choice, expanded = false) {
        const option = choice.selectedOptions[0];
        if (option?.dataset.unitLabel)
            option.textContent = expanded ? option.dataset.unitLabel : option.value;
    }
    function applyLineFormat(row) {
        const anterior = format.value === 'ANTERIOR';
        for (const control of row.querySelectorAll('[data-line-material], [data-line-service]'))
            control.disabled = anterior;
        const need = row.querySelector('[data-line-need]');
        need.disabled = anterior;
        need.readOnly = anterior;
        const unit = field(row, 'Unidad');
        const choice = row.querySelector('[data-line-unit-choice]');
        unit.hidden = anterior;
        choice.hidden = !anterior;
        choice.disabled = !anterior;
        choice.required = anterior;
        if (anterior) {
            choice.value = unit.value;
            unit.value = choice.value;
            showUnitLabel(choice);
        }
    }
    function newRow(){
        if (!format.value) {
            feedback.textContent = 'Selecciona el tipo de formato antes de agregar ítems.';
            format.focus();
            return null;
        }
        if(body.children.length>=500){feedback.textContent='El presupuesto admite hasta 500 partidas.';return null;}
        const row=document.querySelector('#budget-line-template').content.firstElementChild.cloneNode(true);
        body.append(row);renumber();field(row,'CodigoMonedaOrigen').value=header('CodigoMoneda').value;field(row,'CodigoTipoIGVOrigen').value='SIN_IGV';
        field(row,'CentroSAPFICO').value=form.dataset.storeCenter??'';sync(row);applyLineFormat(row);return row;
    }
    function schedule(){if(!editable)return;clearTimeout(timer);timer=setTimeout(calculate,300);}
    async function calculate(){
        const current=++calculationRequest;renumber();
        const incomplete=[...body.querySelectorAll('[data-budget-line]')].some(row=>{const value=field(row,'Cantidad').value;return !/^[0-9]{1,13}(\.[0-9]{1,2})?$/.test(value)||Number(value)<=0;});
        if(incomplete){calculation.textContent='';body.querySelectorAll('[data-line-total]').forEach(element=>element.textContent='—');form.querySelectorAll('[data-budget-net],[data-budget-tax],[data-budget-total]').forEach(element=>element.textContent='—');return;}
        calculation.textContent='Calculando previsualización…';
        try{
            const response=await fetch('/Presupuestos/Calcular',{method:'POST',body:new FormData(form),headers:{Accept:'application/json'}});
            if(current!==calculationRequest)return;
            if(!response.ok||!response.headers.get('content-type')?.includes('application/json')){
                calculation.textContent=response.status===400?(await response.text()).replace(/^"|"$/g,''):'No se pudo calcular. Revisa los datos y vuelve a intentarlo.';
                form.querySelectorAll('[data-budget-net],[data-budget-tax],[data-budget-total]').forEach(element=>element.textContent='—');
                return;
            }
            const data=await response.json();if(current!==calculationRequest)return;
            body.querySelectorAll('[data-budget-line]').forEach((row,index)=>{
                row.querySelector('[data-line-total]').textContent=number(data.lines[index]?.net);
            });
            form.querySelector('[data-budget-net]').textContent=number(data.totals.net);
            form.querySelector('[data-budget-tax]').textContent=number(data.totals.tax);
            form.querySelector('[data-budget-total]').textContent=number(data.totals.total);
            calculation.textContent=data.totals.complete?'Importes calculados a dos decimales.':'Hay precios pendientes. Puedes guardar el borrador, pero no enviarlo hasta completarlos.';
        }catch{if(current===calculationRequest)calculation.textContent='No se pudo calcular. Puedes reintentar modificando el dato.';}
    }
    let pendingStoreZone = false;
    function setZone(value) {
        const zone = header('ZonaTexto');
        zone.value = value ?? '';
        zone.closest('[data-budget-reference]').querySelector('[data-reference-label]').textContent =
            zone.value || 'Sin seleccionar';
    }

    async function metadata(){
        const current=++metadataRequest;const parameters=new URLSearchParams({date:header('FechaEmision').value});
        const client=form.querySelector('[name="Draft.ClienteId"]').value,store=form.querySelector('[name="Draft.TiendaId"]').value;
        if(client)parameters.set('clientId',client);if(store)parameters.set('storeId',store);
        try{
            const response=await fetch('/Presupuestos/DatosIniciales?'+parameters,{headers:{Accept:'application/json'}});
            if(!response.ok||!response.headers.get('content-type')?.includes('application/json'))throw new Error();
            const data=await response.json();if(current!==metadataRequest)return;
            form.querySelector('[data-client-address]').textContent=data.Cliente?.DireccionFiscal||'Sin dirección registrada';
            form.querySelector('[data-store-address]').textContent=data.Tienda?.Direccion||'Sin dirección registrada';
            form.dataset.taxRate=data.Tasa?String(data.Tasa.Valor):'';
            form.dataset.storeCenter=data.Tienda?.CentroSAPFICO??'';
            const sap=header('CodigoSAPProveedor');
            if(sapPending&&!sap.value)sap.value=data.Proveedor?.CodigoSAPProveedor??'';
            sapPending=false;
            if (pendingStoreZone) {
                setZone(data.Tienda?.ZonaTexto);
                pendingStoreZone = false;
            }
            feedback.textContent=data.Tasa?`IGV vigente en la fecha seleccionada: ${number(data.Tasa.Valor*100)} %.`:'No hay tasa de IGV configurada para esta fecha.';
            schedule();
        }catch{if(current===metadataRequest)feedback.textContent='No se pudieron consultar los datos sugeridos. Vuelve a intentarlo.';}
    }
    function materialLookupPrice(item) {
        const currency = header('CodigoMoneda').value;
        const price = currency === 'USD' ? item.priceUsd : item.pricePen;
        if (price == null || !item.priceTaxTreatment ||
            (item.priceTaxTreatment === 'CON_IGV' && !form.dataset.taxRate)) return 'Pendiente';

        const amount = number(netPrice({price, taxTreatment: item.priceTaxTreatment}));
        return currency === 'PEN' ? 'S/ ' + amount : amount + ' ' + currency;
    }
    function close(){if(!busy){lookupRequest++;setDialog(dialog,false);}}
    async function load(){
        const current=++lookupRequest;busy=true;setDialog(dialog,true,true,close);lookupBody.replaceChildren();lookupStatus.textContent='Cargando…';previous.disabled=true;next.disabled=true;
        try{
            const parameters=new URLSearchParams({search:query.elements.search.value,page:String(page)});let endpoint;
            endpoint='/Maestros/'+(lookupMode==='material'?'materiales':lookupMode==='service'?'tipos-servicio':reference.dataset.entity)+'/Ayuda';
            if(reference?.dataset.entity==='tiendas')parameters.set('parentId',form.querySelector('[name="Draft.ClienteId"]').value);
            const response=await fetch(endpoint+'?'+parameters,{headers:{Accept:'application/json'}});
            if(!response.ok||!response.headers.get('content-type')?.includes('application/json'))throw new Error();
            const data=await response.json();if(current!==lookupRequest)return;
            for(const item of data.rows){
                const tr=document.createElement('tr');
                const isMaterial = lookupMode === 'material';
                const values = isMaterial
                    ? [item.code, item.description, [item.unitCode, item.unitName].filter(Boolean).join(' - '), materialLookupPrice(item)]
                    : [item.code, item.description, item.extra ?? ''];
                for(const value of values){const td=document.createElement('td');td.textContent=value;tr.append(td);}
                const cell=document.createElement('td'),button=document.createElement('button');button.type='button';button.className='hyt-button-secondary';button.textContent='Seleccionar';
                if (isMaterial) button.classList.add('hyt-budget-material-select');
                button.addEventListener('click',()=>{
                    if(lookupMode==='material'){material(rowTarget,item);}else if(lookupMode==='service'){field(rowTarget,'TipoServicio').value=item.description;field(rowTarget,'TipoServicio').title=item.description;}else{
                        const previousId=reference.querySelector('input').value;
                        reference.querySelector('input').value=['zonas','especialidades'].includes(reference.dataset.entity)?item.description:String(item.id);reference.querySelector('[data-reference-label]').textContent=item.code+' · '+item.description;
                        if(reference.dataset.entity==='clientes'&&previousId!==String(item.id)){
                            form.querySelector('[data-client-address]').textContent='Consultando dirección…';form.querySelector('[data-store-address]').textContent='Selecciona una tienda';
                            const store=form.querySelector('[data-budget-reference="TiendaId"]');store.querySelector('input').value='';store.querySelector('[data-reference-label]').textContent='Sin seleccionar';
                            sapPending=true;
                            for(const key of ['CodigoSAPProveedor','ContratoMarco'])header(key).value='';form.dataset.storeCenter='';
                            pendingStoreZone = false;
                            setZone('');
                        }
                        if (reference.dataset.entity === 'tiendas') {
                            form.querySelector('[data-store-address]').textContent = 'Consultando dirección…';
                            setZone('');
                            pendingStoreZone = true;
                        }
                        if (reference.dataset.entity === 'zonas') pendingStoreZone = false;
                        if(['clientes','tiendas'].includes(reference.dataset.entity))metadata();
                    }
                    close();schedule();
                });cell.append(button);tr.append(cell);lookupBody.append(tr);
            }
            lookupStatus.textContent=data.rows.length?`${data.total} registros encontrados.`:'No se encontraron registros con los filtros seleccionados.';
            dialog.querySelector('[data-budget-page]').textContent=`Página ${page} · 20 por página`;previous.disabled=page<=1;next.disabled=page*20>=data.total;
        }catch{if(current===lookupRequest)lookupStatus.textContent='No se pudo cargar la ayuda. Revisa los datos seleccionados y vuelve a buscar.';}
        finally{if(current===lookupRequest){busy=false;setDialog(dialog,true,false,close);}}
    }
    function open(mode,target=null){
        if(!editable)return;
        
        if(mode==='reference'&&target.dataset.entity==='tiendas'&&!form.querySelector('[name="Draft.ClienteId"]').value){feedback.textContent='Selecciona primero el cliente.';return;}
        lookupMode=mode;reference=mode==='reference'?target:null;rowTarget=['material','service'].includes(mode)?target:null;page=1;query.reset();
        dialog.querySelector('#budget-lookup-title').textContent=mode==='material'?'Seleccionar material':mode==='service'?'Seleccionar tipo de servicio':'Seleccionar '+({tiendas:'tienda',clientes:'cliente',zonas:'zona',especialidades:'especialidad'}[target.dataset.entity]||'registro');
        const labels = mode === 'material'
            ? ['Código', 'Descripción', 'UM', 'Precio Sin IGV', 'Acción']
            : ['Código', 'Descripción', 'Información', 'Acción'];
        const head=dialog.querySelector('[data-budget-lookup-head]'),tr=document.createElement('tr');head.replaceChildren();for(const label of labels){const th=document.createElement('th');th.textContent=label;tr.append(th);}head.append(tr);load();
    }
    renumber();body.querySelectorAll('[data-budget-line]').forEach(row=>{sync(row);applyLineFormat(row);});
    if(editable){
        let draggedRow = null;
        let dropRow = null;
        function clearDrop() {
            dropRow?.removeAttribute('data-line-drop');
            dropRow = null;
        }

        body.addEventListener('dragstart', event => {
            const handle = event.target.closest('[data-line-drag]');
            if (!handle || !event.dataTransfer) return;
            draggedRow = handle.closest('[data-budget-line]');
            event.dataTransfer.effectAllowed = 'move';
            event.dataTransfer.setData('text/plain', '');
        });
        body.addEventListener('dragover', event => {
            if (!draggedRow) return;
            clearDrop();
            const target = event.target.closest('[data-budget-line]');
            if (!target || target === draggedRow) return;
            event.preventDefault();
            event.dataTransfer.dropEffect = 'move';
            const bounds = target.getBoundingClientRect();
            target.dataset.lineDrop = event.clientY < bounds.top + bounds.height / 2 ? 'before' : 'after';
            dropRow = target;
        });
        body.addEventListener('dragleave', event => {
            if (!body.contains(event.relatedTarget)) clearDrop();
        });
        body.addEventListener('drop', event => {
            if (!draggedRow || !dropRow) return;
            event.preventDefault();
            const before = dropRow.dataset.lineDrop === 'before' ? dropRow : dropRow.nextElementSibling;
            moveLine(draggedRow, before);
            clearDrop();
            draggedRow = null;
        });
        body.addEventListener('dragend', () => {
            clearDrop();
            draggedRow = null;
        });

        format.addEventListener('change', () => {
            body.querySelectorAll('[data-budget-line]').forEach(applyLineFormat);
            feedback.textContent = '';
            schedule();
        });
        for (const eventName of ['pointerdown', 'keydown']) {
            body.addEventListener(eventName, event => {
                if (event.target.matches('[data-line-unit-choice]') && event.key !== 'Tab')
                    showUnitLabel(event.target, true);
            });
        }
        body.addEventListener('focusout', event => {
            if (event.target.matches('[data-line-unit-choice]')) showUnitLabel(event.target);
        });
        body.addEventListener('change', event => {
            if (!event.target.matches('[data-line-unit-choice]')) return;
            const choice = event.target;
            field(choice.closest('[data-budget-line]'), 'Unidad').value = choice.value;
            showUnitLabel(choice);
        });
        form.querySelector('[data-manual-line]').addEventListener('click',()=>{const row=newRow();if(row){field(row,'Descripcion').focus();schedule();}});
        form.querySelectorAll('[data-reference-open]').forEach(button=>button.addEventListener('click',()=>open('reference',button.closest('[data-budget-reference]'))));
        form.querySelectorAll('[data-budget-clear-reference]').forEach(button=>button.addEventListener('click',()=>{const box=button.closest('[data-budget-reference]');if(box.dataset.entity==='zonas')pendingStoreZone=false;box.querySelector('input').value='';box.querySelector('[data-reference-label]').textContent='Sin seleccionar';}));
        body.addEventListener('click',event=>{
            const move = event.target.closest('[data-line-move]');
            if (move) {
                if (move.getAttribute('aria-disabled') === 'true') return;
                const row = move.closest('[data-budget-line]');
                const before = move.dataset.lineMove === 'up' ? row.previousElementSibling : row.nextElementSibling.nextElementSibling;
                moveLine(row, before);
                move.focus();
                return;
            }
            const remove=event.target.closest('[data-remove-line]');if(remove){remove.closest('[data-budget-line]').remove();renumber();schedule();}
            const chooseMaterial=event.target.closest('[data-line-material]');if(chooseMaterial)open('material',chooseMaterial.closest('[data-budget-line]'));
            const service=event.target.closest('[data-line-service]');if(service)open('service',service.closest('[data-budget-line]'));
        });
        body.addEventListener('input',event=>{const row=event.target.closest('[data-budget-line]');if(row){sync(row);if(event.target.matches('[data-origin-price]'))prices.get(row).set(field(row,'CodigoMonedaOrigen').value,field(row,'PrecioManual').value);}});
        header('CodigoMoneda').addEventListener('change',()=>{
            const currency=header('CodigoMoneda').value;
            for(const row of body.querySelectorAll('[data-budget-line]')){
                const cache=prices.get(row);cache.set(field(row,'CodigoMonedaOrigen').value,field(row,'PrecioManual').value);
                field(row,'CodigoMonedaOrigen').value=currency;refreshPrice(row,currency);sync(row);
            }
            feedback.textContent='Revisa precios en la nueva moneda. Los precios se consultan en la moneda seleccionada.';schedule();
        });
        header('FechaEmision').addEventListener('change',()=>metadata());
        form.addEventListener('input',schedule);form.addEventListener('change',schedule);form.addEventListener('submit',renumber);
        if(body.children.length)schedule();
    }
    dialog.querySelectorAll('[data-budget-close]').forEach(button=>button.addEventListener('click',close));
    query.addEventListener('submit',event=>{event.preventDefault();if(!busy){page=1;load();}});
    previous.addEventListener('click',()=>{if(!busy&&page>1){page--;load();}});next.addEventListener('click',()=>{if(!busy){page++;load();}});
}
