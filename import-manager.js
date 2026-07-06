// import-manager.js
// Import Manager for ALSOK VSS PRO demo
// Responsibilities:
// - parse CSV / XLSX files (uses SheetJS on the page)
// - detect dataset type (employees, bases/teams, surveys, alarms)
// - validate, preview and transform data via data-transformer.js
// - commit data into localStorage using existing LS API (avss_ prefix)

(function(global){
  'use strict';

  if(!global.LS){
    console.warn('LS (localStorage helper) not found - creating minimal fallback');
    global.LS = {
      get: k => { try { return JSON.parse(localStorage.getItem('avss_'+k))||null } catch(e){return null} },
      set: (k,v) => { try { localStorage.setItem('avss_'+k, JSON.stringify(v)) } catch(e){} },
      reset: ()=>{ Object.keys(localStorage).filter(k=>k.startsWith('avss_')).forEach(k=>localStorage.removeItem(k)) }
    };
  }

  if(!global.Transformer){
    console.error('data-transformer.js must be loaded before import-manager.js');
  }

  class ImportManager {
    constructor(opts={}){
      this.opts = Object.assign({ previewRows:5 }, opts);
      this.lastPreview = null;
    }

    async parseFile(file){
      const name = file.name.toLowerCase();
      if(name.endsWith('.csv') || name.endsWith('.txt')){
        const text = await file.text();
        return this.parseCSV(text);
      } else if(name.endsWith('.xlsx') || name.endsWith('.xls') || name.endsWith('.ods') || name.endsWith('.htm')){
        return this.parseXLSX(file);
      } else { throw new Error('Unsupported file type: '+file.name); }
    }

    parseCSV(text){
      // simple CSV parser (handles quoted values)
      const rows = [];
      const re = /(?:\r\n|\n|\r)/;
      const lines = text.split(re).filter(r=>r.trim().length>0);
      for(const line of lines){
        const cols = [];
        let cur = '';
        let inQ = false;
        for(let i=0;i<line.length;i++){
          const ch = line[i];
          if(ch==='"'){
            if(inQ && line[i+1]==='"'){ cur+='"'; i++; }
            else inQ = !inQ;
            continue;
          }
          if(ch===',' && !inQ){ cols.push(cur); cur=''; continue; }
          cur+=ch;
        }
        cols.push(cur);
        rows.push(cols);
      }
      return {type:'csv',sheets: [{name:'Sheet1',data:rows}] };
    }

    async parseXLSX(file){
      // uses global XLSX (sheetjs) already loaded in page
      if(!global.XLSX) throw new Error('XLSX library not found');
      const data = await file.arrayBuffer();
      const wb = global.XLSX.read(data, {type:'array'});
      const sheets = wb.SheetNames.map(name=>{
        const ws = wb.Sheets[name];
        const aoa = global.XLSX.utils.sheet_to_json(ws, {header:1, defval:''});
        return {name, data: aoa};
      });
      return {type:'xlsx',sheets};
    }

    detectDataset(aoa){
      // aoa: array of arrays (rows)
      const header = (aoa[0]||[]).map(h=>String(h||'').toLowerCase());
      const has = k => header.some(h=>h.includes(k));

      if(has('mã nv') || has('họ và tên') || has('phòng ban') || has('chức vụ')) return 'employees';
      if(has('base') || has('base') || has('khu vực') || has('tên base') || has('địa chỉ')) return 'bases';
      if(has('q01') || has('q1') || has('đánh giá') || has('ky') || has('ngay')) return 'surveys';
      if(has('ma_mt') || has('ma_mt'.toLowerCase()) || has('siteid') || has('ma_mt')) return 'sites';
      if(has('ma_mt') && has('loai') && has('t_bat_dau')) return 'alarms';
      // fallback: try to guess using row length
      if(header.length>10) return 'employees';
      return 'unknown';
    }

    preview(parsed){
      // pick first sheet, show first N rows
      const sheet = parsed.sheets[0];
      const head = (sheet.data[0]||[]).map(h=>String(h||'').trim());
      const rows = sheet.data.slice(1, 1+this.opts.previewRows).map(r=>r.map(c=>String(c||'')));
      this.lastPreview = {sheet, head, rows, parsed};
      return this.lastPreview;
    }

    validatePreview(preview, dataset){
      const errors = [];
      if(dataset==='employees'){
        // require: mã nv or CCCD or họ và tên
        const idxId = preview.head.findIndex(h=>/mã nv|cccd|id|employee/i.test(h));
        const idxName = preview.head.findIndex(h=>/họ|tên|name/i.test(h));
        if(idxName<0) errors.push('Header missing name column (Họ và tên)');
        if(idxId<0) errors.push('Header missing employee id (Mã NV / CCCD) -- dedup will use name+phone');
      }
      if(dataset==='bases'){
        const idxName = preview.head.findIndex(h=>/tên base|base|tên/i.test(h));
        const idxAddr = preview.head.findIndex(h=>/địa chỉ|address/i.test(h));
        if(idxName<0) errors.push('Header missing base name');
        if(idxAddr<0) errors.push('Header missing address');
      }
      if(dataset==='surveys'){
        const q = preview.head.filter(h=>/q0?1|q0?2|q0?3|q0?4|q0?5|q0?6|q0?7|q0?8|q0?9|q1?0|q11|q11/i.test(h));
        if(q.length<5) errors.push('Less than 5 survey question columns detected (Q01..Q11 expected)');
      }
      return errors;
    }

    async transformAndCommit(dataset){
      if(!this.lastPreview) throw new Error('No preview loaded');
      const sheet = this.lastPreview.sheet;
      const head = this.lastPreview.head;
      const rows = sheet.data.slice(1).map(r=>r.map(c=>String(c||'')));
      const records = [];
      for(const r of rows){
        const rec = {};
        for(let i=0;i<head.length;i++) rec[head[i]] = r[i]||'';
        records.push(rec);
      }
      // call transformer
      let transformed;
      try{
        transformed = Transformer.transform(dataset, head, records);
      }catch(e){
        console.error('Transform error', e); throw e;
      }
      // merge into LS
      const res = this.mergeIntoLS(dataset, transformed);
      return {imported: transformed.length, merged: res.merged, created: res.created};
    }

    mergeIntoLS(dataset, items){
      // Basic merging strategy per dataset
      let key, storeKey;
      if(dataset==='employees'){ key='employeeId'; storeKey='employees'; }
      else if(dataset==='bases' || dataset==='teams'){ key='id'; storeKey='teams'; }
      else if(dataset==='surveys'){ key='id'; storeKey='surveys'; }
      else if(dataset==='sites'){ key='id'; storeKey='sites'; }
      else if(dataset==='alarms'){ key='id'; storeKey='alarms'; }
      else { storeKey=dataset; key='id'; }

      const existing = LS.get(storeKey) || [];
      const map = {}; existing.forEach(e=>{ if(e[key]) map[e[key]] = e; });
      let merged=0, created=0;
      for(const it of items){
        if(!it[key]){
          // attempt to generate id
          it[key] = it.id || it.employeeId || ('gen_'+Math.random().toString(36).slice(2,9));
        }
        if(map[it[key]]){
          // merge shallow
          Object.assign(map[it[key]], it);
          merged++;
        } else { existing.push(it); map[it[key]] = it; created++; }
      }
      LS.set(storeKey, existing);
      return {merged, created, total: existing.length};
    }

    // Utility: normalize SR names (替換 tên teams)
    normalizeTeamNames(){
      const teams = LS.get('teams')||[];
      const map = {
        'base hải phòng':'QRT-HP',
        'base đình vũ':'QRT-HP-02',
        'base hà nội':'QRT-HN01',
        'base hà nam':'QRT-HN02',
        'base vĩnh phúc':'QRT-VP',
        'base hcm':'QRT-HCM01'
      };
      let count=0;
      teams.forEach(t=>{
        const n = String(t.name||'').toLowerCase();
        if(map[n]){ t.code = map[n]; count++; }
      });
      LS.set('teams', teams);
      return count;
    }

  }

  global.ImportManager = ImportManager;

})(window);
