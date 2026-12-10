/* Souqify-bh admin: Sellers module. Loaded from admin.html with <script src="sellers-admin.js?v=1"></script>
 * Adds a "Sellers" sidebar tab: Approvals, Sellers, Enquiries, Inventory, Orders & payouts, Settings. */
(function(){
  const $ = id => document.getElementById(id);
  const esc = s => String(s == null ? '' : s).replace(/[&<>"']/g, c => ({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[c]));
  const bhd = n => (Number(n) || 0).toFixed(3);
  const SL = { sellers:[], enquiries:[], orders:[], products:[], settings:{}, sub:'approvals', loaded:false, invFilter:'all', invQ:'', ordFilter:'all' };
  const ORDER_STATUS = { new:'New order', accepted:'Accepted', packed:'Packed', sent_to_warehouse:'Sent to warehouse', received_at_warehouse:'Received at warehouse', qc_passed:'QC passed', qc_failed:'QC failed', rejected:'Rejected by seller' };
  const isOn = v => v === true || v === 'TRUE' || v === 1 || v === '1';
  const sellerName = id => { const s = SL.sellers.find(x => x.id === id); return s ? s.businessName : '(deleted)'; };
  const defaultFee = () => (SL.settings.sellerDefaultFeePct !== undefined && SL.settings.sellerDefaultFeePct !== '') ? Number(SL.settings.sellerDefaultFeePct) : 10;

  async function call(payload){
    try{
      const r = await fetch(CONFIG.API_URL, { method:'POST', body: JSON.stringify(Object.assign({ password: ADMIN_PASSWORD }, payload)) });
      return await r.json();
    }catch(e){ return { ok:false, error:'Connection problem. Try again.' }; }
  }

  /* ---------- inject sidebar link + panel ---------- */
  function mount(){
    if($('panel-sellers')) return;
    const anchor = document.querySelector('.sb-link[data-tab="accounts"]');
    const ref = $('panel-promocodes');
    if(!anchor || !ref){ return setTimeout(mount, 500); }
    anchor.insertAdjacentHTML('beforebegin', '<div class="sb-link" data-tab="sellers" onclick="switchTab(\'sellers\');Sellers.open()"><span class="ic">🤝</span> Sellers <span id="slNavCount" class="badge active-yes" style="display:none;margin:0 0 0 auto;"></span></div>');
    const panel = document.createElement('div');
    panel.className = 'panel'; panel.id = 'panel-sellers';
    panel.innerHTML = `
      <div class="topbar"><div><h1>Sellers</h1><p>Register sellers, approve their products, manage inventory, seller orders and payouts.</p></div><button class="ghost" onclick="Sellers.load()">↻ Refresh</button></div>
      <div id="slTabs" style="display:flex;gap:6px;flex-wrap:wrap;margin-bottom:16px;"></div>
      <div id="slBody"><p style="color:var(--ink-soft)">Loading…</p></div>
      <div id="slModal" style="display:none;position:fixed;inset:0;background:rgba(0,0,0,.45);z-index:9999;overflow:auto;padding:30px 14px;"><div id="slModalBox" style="background:#fff;border-radius:14px;max-width:640px;margin:0 auto;padding:22px;"></div></div>`;
    ref.parentNode.appendChild(panel);
  }
  mount();

  function tabs(){
    const pend = SL.products.filter(p => p.sellerId && ['pending'].indexOf(p.approvalStatus) !== -1).length;
    const newEnq = SL.enquiries.filter(e => e.status === 'new').length;
    const list = [['approvals','✅ Approvals' + (pend ? ' ('+pend+')' : '')],['sellers','🤝 Sellers'],['enquiries','📨 Enquiries' + (newEnq ? ' ('+newEnq+')' : '')],['inventory','📋 Inventory'],['orders','📦 Orders & payouts'],['settings','⚙️ Settings']];
    $('slTabs').innerHTML = list.map(t => `<button class="${SL.sub===t[0]?'primary':'ghost'} small" onclick="Sellers.sub('${t[0]}')">${t[1]}</button>`).join('');
    const nav = $('slNavCount'); if(nav){ const n = pend + newEnq; nav.style.display = n ? '' : 'none'; nav.textContent = n; }
  }
  function render(){
    if(!$('slBody')) return; tabs();
    ({ approvals:rApprovals, sellers:rSellers, enquiries:rEnquiries, inventory:rInventory, orders:rOrders, settings:rSettings })[SL.sub]();
  }
  function modal(html){ $('slModalBox').innerHTML = html; $('slModal').style.display = 'block'; }
  function closeModal(){ $('slModal').style.display = 'none'; }

  /* ---------- approvals ---------- */
  function rApprovals(){
    const rows = SL.products.filter(p => p.sellerId && ['pending','hold','rejected'].indexOf(p.approvalStatus) !== -1)
      .sort((a, b) => (a.approvalStatus === 'pending' ? 0 : 1) - (b.approvalStatus === 'pending' ? 0 : 1));
    $('slBody').innerHTML = rows.length ? rows.map(p => {
      const s = SL.sellers.find(x => x.id === p.sellerId) || {};
      const fee = (s.commissionPct !== '' && s.commissionPct !== undefined) ? s.commissionPct : defaultFee();
      return `<div class="card"><div style="display:flex;gap:14px;flex-wrap:wrap;">
        <div style="display:flex;gap:6px;flex-wrap:wrap;max-width:210px;">${(p.images||[]).map(u => `<a href="${esc(u)}" target="_blank"><img src="${esc(u)}" style="width:62px;height:62px;object-fit:cover;border-radius:8px;"></a>`).join('')}</div>
        <div style="flex:1;min-width:240px;">
          <h3 style="margin:0 0 4px;">${esc(p.name)} <span class="badge ${p.approvalStatus==='pending'?'active-yes':'active-no'}">${esc(p.approvalStatus)}</span></h3>
          <div style="font-size:12.5px;color:var(--ink-soft);margin-bottom:6px;">Seller: <b>${esc(p.sellerName)}</b> · ${esc(p.category)} · Price <b>${bhd(p.price)} BHD</b>${p.compareAtPrice?' (was '+bhd(p.compareAtPrice)+')':''} · Stock ${esc(p.stock)}${p.submittedAt?' · Submitted '+esc(new Date(p.submittedAt).toLocaleString()):''}</div>
          <div style="font-size:13px;white-space:pre-wrap;max-height:110px;overflow:auto;">${esc(p.description)}</div>
          ${p.features?`<div style="font-size:12.5px;margin-top:6px;white-space:pre-wrap;color:var(--ink-soft);">${esc(p.features)}</div>`:''}
          ${p.approvalReason?`<div style="font-size:12.5px;margin-top:6px;"><b>Last note:</b> ${esc(p.approvalReason)}</div>`:''}
        </div></div>
        <div style="display:flex;gap:10px;flex-wrap:wrap;margin-top:14px;align-items:flex-end;">
          <div class="field" style="max-width:130px;margin:0;"><label>Platform fee %</label><input type="number" step="0.01" min="0" max="100" id="af_${p.id}" value="${esc(fee)}"></div>
          <div class="field" style="max-width:150px;margin:0;"><label>+ Fixed / unit (BHD)</label><input type="number" step="0.001" min="0" id="ax_${p.id}" value="0"></div>
          <div class="field" style="flex:1;min-width:200px;margin:0;"><label>Note / reason <span class="opt">(required for reject / hold)</span></label><input id="ar_${p.id}" placeholder="Emailed to the seller"></div>
        </div>
        <div style="display:flex;gap:8px;margin-top:12px;flex-wrap:wrap;">
          <button class="primary small" onclick="Sellers.review('${p.id}','approve')">✓ Approve &amp; publish</button>
          <button class="ghost small" onclick="Sellers.review('${p.id}','hold')">⏸ Hold</button>
          <button class="ghost small" style="color:#B34141;" onclick="Sellers.review('${p.id}','reject')">✕ Reject</button>
        </div></div>`;
    }).join('') : '<div class="card"><p style="margin:0;color:var(--ink-soft);">🎉 Nothing waiting for approval.</p></div>';
  }
  async function review(id, decision){
    const val = k => ($(k + '_' + id) || {}).value || '';
    const reason = val('ar').trim();
    if(decision !== 'approve' && !reason){ alert('Please type a reason. The seller receives it by email.'); return; }
    if(!confirm((decision === 'approve' ? 'Approve and publish' : decision === 'hold' ? 'Put on hold' : 'Reject') + ' this product and email the seller?')) return;
    const d = await call({ action:'sellerAdminReviewProduct', id, decision, reason, platformFeePct: val('af'), platformFeeFixed: val('ax') });
    if(!d.ok){ alert(d.error); return; } await load();
  }

  /* ---------- sellers ---------- */
  function rSellers(){
    $('slBody').innerHTML = `<div style="margin-bottom:12px;"><button class="primary" onclick="Sellers.sellerForm()">+ Register seller</button></div>` +
      (SL.sellers.length ? `<div class="card" style="padding:0;overflow-x:auto;"><table><tr><th>Store</th><th>Contact</th><th>Address / CR / CPR</th><th>Fee %</th><th>Terms</th><th>Products</th><th>Status</th><th></th></tr>` +
      SL.sellers.map(s => { const n = SL.products.filter(p => p.sellerId === s.id).length;
        return `<tr><td><b>${esc(s.businessName)}</b><br><span class="muted">${esc(s.id)}</span></td><td>${esc(s.contactName)}<br>${esc(s.email)}<br>${esc(s.phone)}</td><td style="max-width:220px;">${esc(s.address)}<br><span class="muted">${s.sellerType==='person'?'Person · CPR: '+esc(s.cprNumber||'-'):'Business · CR: '+esc(s.crNumber||'-')}</span></td>
        <td>${s.commissionPct===''||s.commissionPct===undefined?'<span class="muted">default ('+defaultFee()+')</span>':esc(s.commissionPct)}</td>
        <td>${s.termsVersion?'<span class="badge active-yes">v'+esc(s.termsVersion)+'</span><br><span class="muted">'+esc(s.termsAcceptedAt)+'</span>':'<span class="badge active-no">Not accepted</span>'}</td>
        <td>${n}</td><td><span class="badge ${s.status==='active'?'active-yes':'active-no'}">${esc(s.status)}</span></td>
        <td style="white-space:nowrap;"><button class="ghost small" onclick="Sellers.sellerForm('${s.id}')">Edit</button> <button class="ghost small" onclick="Sellers.resetPw('${s.id}')">Reset pw</button> <button class="ghost small" onclick="Sellers.toggle('${s.id}')">${s.status==='active'?'Suspend':'Activate'}</button></td></tr>`; }).join('') + '</table></div>'
      : '<div class="card"><p style="margin:0;color:var(--ink-soft);">No sellers yet. Register one, or convert an enquiry.</p></div>');
  }
  function sellerForm(id, pre){
    const s = id ? SL.sellers.find(x => x.id === id) : (pre || {});
    const f = (k, label, req, type) => `<div class="field"><label>${label}${req?' *':' <span class="opt">(optional)</span>'}</label><input id="sf_${k}" type="${type||'text'}" value="${esc(s[k]||'')}"></div>`;
    modal(`<h3 style="margin:0 0 12px;">${id?'Edit seller':'Register seller'}</h3>
      <div style="display:flex;gap:10px;flex-wrap:wrap;">${f('businessName','Store / business name',1)}${f('contactName','Contact name',1)}</div>
      <div style="display:flex;gap:10px;flex-wrap:wrap;">${id?`<div class="field"><label>Email (login)</label><input value="${esc(s.email)}" disabled></div>`:f('email','Email (login)',1,'email')}${f('phone','Phone',1)}${f('whatsapp','WhatsApp',0)}</div>
      <div style="display:flex;gap:10px;flex-wrap:wrap;">${f('flat','Flat / shop',0)}${f('building','Building',1)}${f('road','Road',1)}</div>
      <div class="field"><label>Seller type *</label><div style="display:flex;gap:18px;flex-wrap:wrap;"><label style="display:flex;gap:6px;align-items:center;font-weight:600;"><input type="radio" name="sf_sellerType" value="business" ${s.sellerType==='person'?'':'checked'} onchange="Sellers.typeToggle()"> Business</label><label style="display:flex;gap:6px;align-items:center;font-weight:600;"><input type="radio" name="sf_sellerType" value="person" ${s.sellerType==='person'?'checked':''} onchange="Sellers.typeToggle()"> Person (individual)</label></div></div>
      <div style="display:flex;gap:10px;flex-wrap:wrap;">${f('block','Block',1)}${f('area','Area',1)}</div>
      <div id="sf_crWrap" style="display:${s.sellerType==='person'?'none':'block'};">${f('crNumber','CR number',0)}</div>
      <div id="sf_cprWrap" style="display:${s.sellerType==='person'?'block':'none'};">${f('cprNumber','CPR number (9 digits)',1)}</div>
      <div style="display:flex;gap:10px;flex-wrap:wrap;"><div class="field"><label>Seller fee % <span class="opt">(blank = default ${defaultFee()}%)</span></label><input id="sf_commissionPct" type="number" step="0.01" value="${esc(s.commissionPct===undefined?'':s.commissionPct)}"></div>${id?'':'<div class="field"><label>Seller password <span class="opt">(min 8 characters, blank = auto-generate)</span></label><input id="sf_sellerPassword" autocomplete="new-password"></div>'}</div>
      <div class="field"><label>Internal notes <span class="opt">(optional)</span></label><textarea id="sf_notes" rows="2">${esc(s.notes||'')}</textarea></div>
      <input type="hidden" id="sf_enquiryId" value="${esc(s.enquiryId||'')}">
      <p id="sfMsg" style="color:#B34141;font-size:12.5px;min-height:16px;"></p>
      <div style="display:flex;gap:8px;"><button class="primary" onclick="Sellers.saveSeller('${id||''}')">${id?'Save':'Create &amp; email login'}</button><button class="ghost" onclick="Sellers.close()">Cancel</button></div>`);
  }
  async function saveSeller(id){
    const keys = ['businessName','contactName','email','phone','whatsapp','flat','building','road','block','area','crNumber','cprNumber','commissionPct','sellerPassword','notes','enquiryId'];
    const p = { action: id ? 'sellerAdminUpdate' : 'sellerAdminCreate', id: id || undefined };
    keys.forEach(k => { const el = $('sf_' + k); if(el) p[k] = el.value; });
    const tr = document.querySelector('input[name=sf_sellerType]:checked'); p.sellerType = tr ? tr.value : 'business';
    if(p.sellerType === 'person'){ p.crNumber = ''; if(!/^\d{9}$/.test(String(p.cprNumber||'').replace(/\s+/g,''))){ $('sfMsg').textContent = 'Individual sellers need a valid 9-digit CPR number.'; return; } } else { p.cprNumber = ''; }
    $('sfMsg').textContent = 'Saving…';
    const d = await call(p);
    if(!d.ok){ $('sfMsg').textContent = d.error; return; }
    closeModal(); await load();
    if(d.tempPassword) alert('Seller created. Login details were emailed.\n\nTemporary password: ' + d.tempPassword);
  }
  async function resetPw(id){ if(!confirm('Generate a new temporary password and email it to this seller?')) return; const d = await call({ action:'sellerAdminResetPassword', id }); alert(d.ok ? 'Done. New temporary password: ' + d.tempPassword : d.error); }
  async function toggle(id){
    const s = SL.sellers.find(x => x.id === id), to = s.status === 'active' ? 'suspended' : 'active';
    if(!confirm(to === 'suspended' ? 'Suspend this seller? Their products are hidden from the store immediately.' : 'Reactivate this seller? Their approved products go live again.')) return;
    const d = await call({ action:'sellerAdminUpdate', id, status: to }); if(!d.ok) alert(d.error); await load();
  }

  /* ---------- enquiries ---------- */
  function rEnquiries(){
    $('slBody').innerHTML = SL.enquiries.length ? SL.enquiries.map(e => `<div class="card"><div style="display:flex;justify-content:space-between;flex-wrap:wrap;gap:8px;">
      <div><b>${esc(e.businessName)}</b> <span class="badge ${e.status==='new'?'active-yes':'active-no'}">${esc(e.status)}</span><br><span class="muted">${esc(new Date(e.createdAt).toLocaleString())} · ${esc(e.id)}</span></div>
      <div style="font-size:13px;text-align:right;">${esc(e.contactName)}<br>${esc(e.email)} · ${esc(e.phone)}</div></div>
      <p style="font-size:13px;margin:10px 0 4px;"><b>Sells:</b> ${esc(e.productType||'-')} · <b>Type:</b> ${e.sellerType==='person'?'Person':'Business'} · ${e.sellerType==='person'?'<b>CPR:</b> '+esc(e.cprNumber||'-'):'<b>CR:</b> '+esc(e.crNumber||'-')}</p>${e.message?`<p style="font-size:13px;margin:0 0 8px;white-space:pre-wrap;">${esc(e.message)}</p>`:''}
      <div style="display:flex;gap:8px;flex-wrap:wrap;align-items:center;">
        <select onchange="Sellers.enqStatus('${e.id}',this.value)">${['new','contacted','converted','declined'].map(s => `<option ${e.status===s?'selected':''}>${s}</option>`).join('')}</select>
        <input id="en_${e.id}" placeholder="Internal note" value="${esc(e.adminNote||'')}" style="flex:1;min-width:160px;padding:8px;border:1.5px solid var(--line);border-radius:9px;" onchange="Sellers.enqNote('${e.id}',this.value)">
        <a class="ghost small" style="text-decoration:none;padding:8px 12px;border-radius:9px;border:1.5px solid var(--line);" target="_blank" href="https://wa.me/${esc(String(e.phone).replace(/\D/g,''))}">WhatsApp</a>
        ${e.status!=='converted'?`<button class="primary small" onclick="Sellers.convert('${e.id}')">Create seller account</button>`:''}
      </div></div>`).join('') : '<div class="card"><p style="margin:0;color:var(--ink-soft);">No enquiries yet.</p></div>';
  }
  async function enqStatus(id, v){ await call({ action:'sellerAdminUpdateEnquiry', id, status:v }); await load(); }
  async function enqNote(id, v){ await call({ action:'sellerAdminUpdateEnquiry', id, adminNote:v }); }
  function convert(id){ const e = SL.enquiries.find(x => x.id === id); sellerForm('', { businessName:e.businessName, contactName:e.contactName, email:e.email, phone:e.phone, sellerType:e.sellerType||'business', crNumber:e.crNumber, cprNumber:e.cprNumber, enquiryId:e.id }); }

  /* ---------- inventory (own vs each seller) ---------- */
  function rInventory(){
    let rows = SL.products.filter(p => isOn(p.active) || p.sellerId || true);
    if(SL.invFilter === 'own') rows = rows.filter(p => !p.sellerId);
    else if(SL.invFilter !== 'all') rows = rows.filter(p => p.sellerId === SL.invFilter);
    const q = SL.invQ.toLowerCase(); if(q) rows = rows.filter(p => (p.name + ' ' + p.category).toLowerCase().indexOf(q) !== -1);
    const own = SL.products.filter(p => !p.sellerId), oth = SL.products.filter(p => p.sellerId);
    $('slBody').innerHTML = `<div class="card" style="display:flex;gap:10px;flex-wrap:wrap;align-items:center;">
      <select onchange="Sellers.invF(this.value)"><option value="all">All products (${SL.products.length})</option><option value="own" ${SL.invFilter==='own'?'selected':''}>SOUQIFYBH own (${own.length})</option>${SL.sellers.map(s => `<option value="${s.id}" ${SL.invFilter===s.id?'selected':''}>${esc(s.businessName)} (${SL.products.filter(p=>p.sellerId===s.id).length})</option>`).join('')}</select>
      <input placeholder="Search name / category" value="${esc(SL.invQ)}" oninput="Sellers.invS(this.value)" style="padding:9px;border:1.5px solid var(--line);border-radius:9px;flex:1;min-width:160px;">
      <span class="muted">${own.length} own · ${oth.length} from sellers</span></div>
      <div class="card" style="padding:0;overflow-x:auto;"><table><tr><th></th><th>Product</th><th>Sold by</th><th>Price</th><th>Stock</th><th>Approval</th><th>Visible</th><th>Fee</th></tr>` +
      rows.map(p => { const st = p.approvalStatus || 'approved'; const seller = !!p.sellerId;
        return `<tr><td><img src="${esc((p.images||[])[0]||'')}" style="width:40px;height:40px;object-fit:cover;border-radius:7px;"></td><td><b>${esc(p.name)}</b><br><span class="muted">${esc(p.category)}</span></td>
        <td>${seller?esc(p.sellerName||sellerName(p.sellerId)):'<b>SOUQIFYBH</b>'}</td><td>${bhd(p.price)}</td>
        <td><input type="number" min="0" value="${Number(p.stock)||0}" style="width:72px;padding:6px;border:1.5px solid var(--line);border-radius:8px;" onchange="Sellers.stock('${p.id}',this.value)"></td>
        <td><span class="badge ${st==='approved'?'active-yes':'active-no'}">${esc(st)}</span></td>
        <td><input type="checkbox" ${isOn(p.active)?'checked':''} ${st!=='approved'?'disabled':''} onchange="Sellers.vis('${p.id}',this.checked)"></td>
        <td>${seller&&st==='approved'?`${esc(p.platformFeePct)}%${Number(p.platformFeeFixed)>0?' + '+bhd(p.platformFeeFixed):''} <button class="ghost small" onclick="Sellers.editFee('${p.id}')">Edit</button>`:'-'}</td></tr>`; }).join('') + '</table></div>';
  }
  async function stock(id, v){ const d = await call({ action:'updateProduct', id, stock: Number(v) || 0 }); if(!d.ok) alert(d.error); else { const p = SL.products.find(x => x.id === id); if(p) p.stock = Number(v) || 0; } }
  async function vis(id, v){ const d = await call({ action:'updateProduct', id, active: v }); if(!d.ok) alert(d.error); else { const p = SL.products.find(x => x.id === id); if(p) p.active = v; } }
  async function editFee(id){
    const p = SL.products.find(x => x.id === id);
    const pct = prompt('Platform fee % for "' + p.name + '":', p.platformFeePct); if(pct === null) return;
    const fx = prompt('Fixed fee per unit (BHD), 0 for none:', p.platformFeeFixed || 0); if(fx === null) return;
    const d = await call({ action:'sellerAdminReviewProduct', id, decision:'approve', reason: p.approvalReason || '', platformFeePct: pct, platformFeeFixed: fx });
    if(!d.ok) alert(d.error); await load();
  }

  /* ---------- seller orders & payouts ---------- */
  function rOrders(){
    let rows = SL.orders; if(SL.ordFilter !== 'all') rows = rows.filter(o => o.sellerId === SL.ordFilter);
    const due = rows.filter(o => o.customerStatus === 'delivered' && o.payoutStatus !== 'paid');
    const dueTotal = due.reduce((s, o) => s + Number(o.net || 0), 0);
    $('slBody').innerHTML = `<div class="card" style="display:flex;gap:10px;flex-wrap:wrap;align-items:center;">
      <select onchange="Sellers.ordF(this.value)"><option value="all">All sellers</option>${SL.sellers.map(s => `<option value="${s.id}" ${SL.ordFilter===s.id?'selected':''}>${esc(s.businessName)}</option>`).join('')}</select>
      <span class="muted">Payable now (delivered, unpaid): <b>${bhd(dueTotal)} BHD</b></span><span style="flex:1"></span>
      <input id="payRef" placeholder="Payment reference" style="padding:9px;border:1.5px solid var(--line);border-radius:9px;"><button class="primary small" onclick="Sellers.pay()">Mark selected as paid</button></div>
      <div class="card" style="padding:0;overflow-x:auto;"><table><tr><th></th><th>Order</th><th>Seller</th><th>Items</th><th>Sales</th><th>Fee</th><th>Delivery</th><th>Payout</th><th>Seller status</th><th>Customer order</th><th>Payout</th></tr>` +
      (rows.length ? rows.map(o => `<tr><td><input type="checkbox" class="payChk" value="${esc(o.id)}" ${o.customerStatus==='delivered'&&o.payoutStatus!=='paid'?'':'disabled'}></td>
        <td><b>${esc(o.orderId)}</b><br><span class="muted">${esc(new Date(o.createdAt).toLocaleDateString())}</span></td><td>${esc(sellerName(o.sellerId))}</td>
        <td style="font-size:12px;">${o.items.map(i => esc(i.name)+' ×'+i.qty).join('<br>')}</td><td>${bhd(o.gross)}</td><td>${bhd(o.platformFee)}</td>
        <td><input type="number" step="0.001" value="${bhd(o.deliveryCharge)}" style="width:80px;padding:5px;border:1.5px solid var(--line);border-radius:7px;" onchange="Sellers.delivery('${esc(o.id)}',this.value)"></td><td><b>${bhd(o.net)}</b></td>
        <td><select onchange="Sellers.ordStatus('${esc(o.id)}',this.value)">${Object.keys(ORDER_STATUS).map(k => `<option value="${k}" ${o.sellerStatus===k?'selected':''}>${ORDER_STATUS[k]}</option>`).join('')}</select>${o.sellerNote?`<div class="muted" style="max-width:170px;">${esc(o.sellerNote)}</div>`:''}</td>
        <td><span class="badge active-no">${esc(o.customerStatus||'-')}</span></td><td><span class="badge ${o.payoutStatus==='paid'?'active-yes':'active-no'}">${esc(o.payoutStatus||'pending')}</span></td></tr>`).join('') : '<tr class="empty-row"><td colspan="11">No seller orders yet.</td></tr>') + '</table></div>';
  }
  async function ordStatus(id, status){ const note = (status === 'qc_failed' || status === 'rejected') ? (prompt('Add a note for the seller (reason):') || '') : ''; const d = await call({ action:'sellerAdminUpdateOrder', id, status, note: note || undefined }); if(!d.ok) alert(d.error); await load(); }
  async function delivery(id, v){ const d = await call({ action:'sellerAdminUpdateOrder', id, deliveryCharge: v }); if(!d.ok) alert(d.error); await load(); }
  async function pay(){
    const ids = Array.from(document.querySelectorAll('.payChk:checked')).map(c => c.value);
    if(!ids.length){ alert('Tick the delivered orders you have paid.'); return; }
    if(!confirm('Mark ' + ids.length + ' order(s) as paid and email the seller(s)?')) return;
    const d = await call({ action:'sellerAdminSetPayout', ids, status:'paid', ref: ($('payRef') || {}).value || '' }); if(!d.ok) alert(d.error); await load();
  }

  /* ---------- settings ---------- */
  function rSettings(){
    $('slBody').innerHTML = `<div class="card" style="max-width:520px;"><h3 style="margin-top:0;">Seller platform settings</h3>
      <div class="field"><label>Default platform fee (%)</label><input id="ss_fee" type="number" step="0.01" min="0" max="100" value="${esc(SL.settings.sellerDefaultFeePct===undefined||SL.settings.sellerDefaultFeePct===''?10:SL.settings.sellerDefaultFeePct)}"></div>
      <div class="field"><label>Delivery charge per seller order (BHD), paid by the seller</label><input id="ss_del" type="number" step="0.001" min="0" value="${esc(SL.settings.sellerDeliveryChargeBHD||0)}"></div>
      <p class="muted">Shown in the seller terms and used for new orders. Existing orders keep the delivery charge they were created with (edit it per order in "Orders &amp; payouts"). The fee % on each product is set when you approve it. Current terms version: v${esc(SL.termsVersion||'')}.</p>
      <button class="primary" onclick="Sellers.saveSettings()">Save</button> <span id="ssMsg" class="muted"></span></div>`;
  }
  async function saveSettings(){
    const d = await call({ action:'updateSettings', settings:{ sellerDefaultFeePct: $('ss_fee').value, sellerDeliveryChargeBHD: $('ss_del').value } });
    $('ssMsg').textContent = d.ok ? '✓ Saved' : (d.error || 'Failed'); if(d.ok) await load(true);
  }

  /* ---------- load ---------- */
  async function load(keepSub){
    const d = await call({ action:'sellerAdminBootstrap' });
    if(!d.ok){ if($('slBody')) $('slBody').innerHTML = '<div class="card"><p style="color:#B34141;margin:0;">Could not load sellers: ' + esc(d.error) + '. Make sure seller-addon.gs is added and re-deployed as a NEW version.</p></div>'; return; }
    SL.sellers = d.sellers; SL.enquiries = d.enquiries; SL.orders = d.sellerOrders; SL.products = d.products; SL.settings = d.settings || {}; SL.termsVersion = d.termsVersion; SL.loaded = true;
    render();
  }
  function typeToggle(){ const r = document.querySelector('input[name=sf_sellerType]:checked'), p = r && r.value === 'person'; const c = $('sf_crWrap'), q = $('sf_cprWrap'); if(c) c.style.display = p ? 'none' : 'block'; if(q) q.style.display = p ? 'block' : 'none'; }
  window.Sellers = {
    open(){ if(!SL.loaded) load(); else render(); }, load, sub(t){ SL.sub = t; render(); }, close:closeModal, review, sellerForm, saveSeller, typeToggle, resetPw, toggle,
    enqStatus, enqNote, convert, invF(v){ SL.invFilter = v; render(); }, invS(v){ SL.invQ = v; clearTimeout(SL._t); SL._t = setTimeout(() => { render(); const el = document.querySelector('#slBody input[placeholder^="Search"]'); if(el){ el.focus(); el.setSelectionRange(v.length, v.length); } }, 250); },
    stock, vis, editFee, ordF(v){ SL.ordFilter = v; render(); }, ordStatus, delivery, pay, saveSettings
  };
  // background load shortly after admin login so the nav badge shows pending approvals
  const bg = setInterval(() => { if(typeof ADMIN_PASSWORD !== 'undefined' && ADMIN_PASSWORD){ clearInterval(bg); load(); } }, 1500);
})();
