(function(root,factory){
  if(typeof module==="object"&&module.exports)module.exports=factory();
  else root.OMSDriveSync=factory();
})(typeof globalThis!=="undefined"?globalThis:this,function(){
  "use strict";

  const ID=/^[A-Za-z0-9_-]{1,200}$/;
  const SHA256=/^[a-f0-9]{64}$/i;
  const TEXT_FIELDS=["time","office","area","feeder","status","phase","cause","causeCertainty","weather","place","repair","eventType"];
  const NUMBER_FIELDS=["minutes","impacted","load"];
  class SyncError extends Error{
    constructor(kind){super(kind);this.kind=kind;}
  }
  const invalid=()=>{throw new SyncError("invalid");};
  const object=value=>value!==null&&typeof value==="object"&&!Array.isArray(value);
  const identifier=value=>typeof value==="string"&&ID.test(value);
  const checksum=value=>typeof value==="string"&&SHA256.test(value);
  const integer=value=>Number.isSafeInteger(value)&&value>=0;
  const nonempty=value=>typeof value==="string"&&value.trim().length>0;
  function calendarDate(value){
    if(typeof value!=="string"||!/^\d{4}-\d{2}-\d{2}$/.test(value))return false;
    const parsed=new Date(value+"T00:00:00Z");
    return Number.isFinite(parsed.getTime())&&parsed.toISOString().slice(0,10)===value;
  }
  function timestamp(value){
    if(typeof value!=="string"||!/^\d{4}-\d{2}-\d{2}T\d{2}:\d{2}:\d{2}(?:\.\d{1,3})?(?:Z|[+-]\d{2}:\d{2})$/.test(value))return false;
    return calendarDate(value.slice(0,10))&&Number(value.slice(11,13))<24&&Number(value.slice(14,16))<60&&Number(value.slice(17,19))<60&&Number.isFinite(Date.parse(value));
  }
  function readEndpoint(value){
    try{
      const url=new URL(value);
      return url.protocol==="https:"&&url.hostname==="script.google.com"&&!url.port&&!url.username&&!url.password&&!url.search&&!url.hash&&/^\/macros\/s\/[A-Za-z0-9_-]+\/exec$/.test(url.pathname)?url.href:"";
    }catch(error){return "";}
  }
  function validateManifest(value){
    if(!object(value)||!identifier(value.revision)||!identifier(value.generation)||!timestamp(value.createdAt))invalid();
    for(const role of ["low","high"]){
      const file=value[role];
      if(!object(file)||!identifier(file.id)||!nonempty(file.name)||!integer(file.size)||file.size===0||!checksum(file.sha256)||!integer(file.count)||file.count===0)invalid();
    }
    const dataset=value.dataset;
    if(!object(dataset)||!identifier(dataset.id)||!checksum(dataset.sha256)||!integer(dataset.count)||dataset.count!==value.low.count+value.high.count)invalid();
    if(new Set([value.revision,value.low.id,value.high.id,dataset.id]).size!==4)invalid();
    return value;
  }
  async function defaultDigest(text){
    if(!globalThis.crypto?.subtle||typeof TextEncoder==="undefined")invalid();
    const bytes=await globalThis.crypto.subtle.digest("SHA-256",new TextEncoder().encode(text));
    return Array.from(new Uint8Array(bytes),byte=>byte.toString(16).padStart(2,"0")).join("");
  }
  async function validateSnapshot(value,manifest,digest){
    if(!object(value)||value.ok!==true||value.schemaVersion!==1||value.revision!==manifest.revision||value.generation!==manifest.generation||value.createdAt!==manifest.createdAt||value.lowName!==manifest.low.name||value.highName!==manifest.high.name||!Array.isArray(value.records)||value.records.length!==manifest.dataset.count)invalid();
    const ids=new Set();let low=0,high=0;
    for(const record of value.records){
      if(!object(record)||!nonempty(record.id)||typeof record.reportYear!=="string"||!/^\d{4}$/.test(record.reportYear)||!calendarDate(record.date))invalid();
      if(record.source==="แรงต่ำ")low++;else if(record.source==="แรงสูง")high++;else invalid();
      for(const field of TEXT_FIELDS)if(record[field]!=null&&typeof record[field]!=="string")invalid();
      for(const field of NUMBER_FIELDS)if(record[field]!=null&&(typeof record[field]!=="number"||!Number.isFinite(record[field])))invalid();
      const key=JSON.stringify([record.source,record.reportYear,record.id]);
      if(ids.has(key))invalid();ids.add(key);
    }
    if(low!==manifest.low.count||high!==manifest.high.count)invalid();
    const actual=await digest(JSON.stringify(value.records));
    if(typeof actual!=="string"||actual.toLowerCase()!==manifest.dataset.sha256.toLowerCase())invalid();
    return value;
  }
  function manifestIdentity(manifest){
    return JSON.stringify([manifest.revision,manifest.generation,manifest.createdAt,
      ...[manifest.low,manifest.high].flatMap(file=>[file.id,file.name,file.size,file.sha256.toLowerCase(),file.count]),
      manifest.dataset.id,manifest.dataset.sha256.toLowerCase(),manifest.dataset.count]);
  }

  class OMSDriveSync{
    constructor(config={},options={}){
      this.config={...config,readUrl:readEndpoint(config.readUrl)};
      this.fetchImpl=options.fetchImpl||(typeof globalThis.fetch==="function"?globalThis.fetch.bind(globalThis):null);
      this.readCache=options.readCache||async function(){return null;};
      this.writeCache=options.writeCache||async function(){};
      this.onData=options.onData||function(){};
      this.onStatus=options.onStatus||function(){};
      this.digestImpl=options.digestImpl||defaultDigest;
      this.timeoutMs=Number.isFinite(options.timeoutMs)&&options.timeoutMs>0?options.timeoutMs:45000;
      this._sequence=0;this._inflight=null;this._manifest=null;this._snapshot=null;
      this._deliveryTail=Promise.resolve();this._cacheTail=Promise.resolve();
    }
    _current(request){return request.id===this._sequence;}
    _assertCurrent(request,allowTimeout=false){
      if(!this._current(request)||request.cancelled||(!allowTimeout&&request.timedOut))throw new SyncError("cancelled");
    }
    _status(request,status){
      if(!this._current(request))return;
      try{this.onStatus(status);}catch(error){}
    }
    async _fetchJSON(request,action,revision){
      this._assertCurrent(request);
      const url=new URL(this.config.readUrl);
      url.searchParams.set("action",action);
      if(revision)url.searchParams.set("revision",revision);
      url.searchParams.set("_nonce",Date.now()+"-"+request.id);
      let response;
      try{
        response=await this.fetchImpl(url.href,{method:"GET",mode:"cors",credentials:"omit",redirect:"follow",cache:"no-store",headers:{Accept:"application/json"},signal:request.controller.signal});
      }catch(error){
        this._assertCurrent(request);
        throw new SyncError("network");
      }
      this._assertCurrent(request);
      if(!response||response.ok!==true)throw new SyncError("network");
      let value;
      try{value=await response.json();}catch(error){throw new SyncError(error instanceof SyntaxError?"invalid":"network");}
      this._assertCurrent(request);
      return value;
    }
    async _readRemote(request){
      const result=await this._fetchJSON(request,"latest");
      if(!object(result)||result.ok!==true||result.schemaVersion!==1||!("latest" in result))invalid();
      if(result.latest===null)return {empty:true};
      const manifest=validateManifest(result.latest);
      if(this._manifest&&this._snapshot&&manifest.revision===this._manifest.revision){
        if(manifestIdentity(manifest)!==manifestIdentity(this._manifest))invalid();
        return {manifest,snapshot:this._snapshot,unchanged:true};
      }
      const snapshot=await this._fetchJSON(request,"dataset",manifest.revision);
      await validateSnapshot(snapshot,manifest,this.digestImpl);
      this._assertCurrent(request);
      return {manifest,snapshot};
    }
    async _deliver(request,snapshot,manifest,cached){
      const delivery=this._deliveryTail.then(async()=>{
        this._assertCurrent(request,cached);
        await this.onData(snapshot,{cached,manifest,isCurrent:()=>this._current(request)});
        this._assertCurrent(request,cached);
      });
      this._deliveryTail=delivery.catch(()=>{});
      await delivery;
      this._assertCurrent(request,cached);
      this._manifest=manifest;this._snapshot=snapshot;
    }
    async _persist(request,value){
      const operation=this._cacheTail.then(async()=>{
        if(!this._current(request))return;
        await this.writeCache(value);
      });
      this._cacheTail=operation.catch(()=>{});
      try{await operation;return true;}catch(error){return false;}
    }
    async _applyRemote(request,result){
      this._assertCurrent(request);
      if(result.empty){
        await this._deliveryTail;
        this._assertCurrent(request);
        this._manifest=null;this._snapshot=null;
        await this._persist(request,null);
        this._status(request,{kind:"empty",message:"ยังไม่มีชุดข้อมูลที่เผยแพร่ครบทั้งแรงต่ำและแรงสูงใน Google Drive",manifest:null,snapshot:null});
        return null;
      }
      const {manifest,snapshot}=result;
      if(!result.unchanged)await this._deliver(request,snapshot,manifest,false);
      this._assertCurrent(request);
      const saved=await this._persist(request,{schemaVersion:1,folderId:this.config.folderId,readUrl:this.config.readUrl,revision:manifest.revision,manifest,snapshot});
      this._assertCurrent(request);
      this._status(request,{kind:"ready",message:saved?"โหลดข้อมูลล่าสุดจาก Google Drive แล้ว":"โหลดข้อมูลล่าสุดจาก Google Drive แล้ว แต่บันทึกสำเนาในเบราว์เซอร์ไม่ได้",manifest,snapshot});
      return snapshot;
    }
    async _handleFailure(request,error){
      if(!this._current(request)||error?.kind==="cancelled")return null;
      if(error?.kind==="network"&&!this._snapshot){
        try{
          const cached=await this.readCache();
          this._assertCurrent(request,true);
          if(object(cached)&&cached.schemaVersion===1&&cached.folderId===this.config.folderId&&cached.readUrl===this.config.readUrl&&cached.revision===cached.manifest?.revision){
            const manifest=validateManifest(cached.manifest);
            const snapshot=await validateSnapshot(cached.snapshot,manifest,this.digestImpl);
            await this._deliver(request,snapshot,manifest,true);
            this._status(request,{kind:"cached",message:"เชื่อมต่อ Google Drive ไม่ได้ กำลังแสดงสำเนาข้อมูลที่บันทึกไว้ในเบราว์เซอร์",manifest,snapshot});
            return snapshot;
          }
        }catch(cacheError){
          if(!this._current(request)||cacheError?.kind==="cancelled")return null;
        }
      }
      const message=error?.kind==="invalid"?"ข้อมูลจาก Google Drive ไม่สมบูรณ์หรือไม่ผ่านการตรวจสอบ":"ไม่สามารถโหลดข้อมูลล่าสุดจาก Google Drive ได้";
      this._status(request,{kind:"error",message:message+(this._snapshot?" กำลังแสดงข้อมูลชุดเดิม":""),manifest:this._manifest,snapshot:this._snapshot});
      return null;
    }
    // Call refresh on startup and on the page's refresh interval. No background timer is created here.
    refresh({force=false}={}){
      if(this._inflight&&!force)return this._inflight.promise;
      if(this._inflight)this._inflight.cancel();
      const request={id:++this._sequence,controller:new AbortController(),timedOut:false,cancelled:false};
      if(!identifier(this.config.folderId)||!this.config.readUrl||typeof this.fetchImpl!=="function"){
        this._status(request,{kind:"unconfigured",message:"ยังไม่ได้ตั้งค่าการเชื่อมต่อ Google Drive"});
        return Promise.resolve(null);
      }
      const cancelled=new Promise((resolve,reject)=>{
        request.cancel=()=>{request.cancelled=true;request.controller.abort();reject(new SyncError("cancelled"));};
      });
      const timeout=new Promise((resolve,reject)=>{
        request.timer=setTimeout(()=>{request.timedOut=true;request.controller.abort();reject(new SyncError("network"));},this.timeoutMs);
      });
      this._status(request,{kind:"loading",message:"กำลังโหลดข้อมูลล่าสุดจาก Google Drive",manifest:this._manifest,snapshot:this._snapshot});
      request.promise=Promise.race([this._readRemote(request),timeout,cancelled])
        .then(result=>{clearTimeout(request.timer);return this._applyRemote(request,result);})
        .catch(error=>{clearTimeout(request.timer);return this._handleFailure(request,error);})
        .finally(()=>{clearTimeout(request.timer);if(this._inflight===request)this._inflight=null;});
      this._inflight=request;
      return request.promise;
    }
    dispose(){
      this._sequence++;
      if(this._inflight)this._inflight.cancel();
      this._inflight=null;
    }
  }
  return OMSDriveSync;
});
