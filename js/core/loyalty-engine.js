import { DB } from './db.js';
import { Utils } from './utils.js';
import { Audit } from './audit.js';

export const DEFAULT_LOYALTY_CONFIG = {
  enabled: true,
  earnPerAmount: 1000,    // Spend 1,000 MMK -> earn earnPoints
  earnPoints: 1,
  pointValue: 10,         // 1 Point = 10 MMK discount
  minRedeemPoints: 10,
  maxRedeemPct: 50,       // Max 50% of invoice payable with points
  tiers: [
    { id: 'mt_bronze', name: 'Bronze', minPoints: 0, multiplier: 1, color: '#b45309' },
    { id: 'mt_silver', name: 'Silver', minPoints: 500, multiplier: 1.25, color: '#475569' },
    { id: 'mt_gold', name: 'Gold', minPoints: 2000, multiplier: 1.5, color: '#ca8a04' },
    { id: 'mt_platinum', name: 'Platinum', minPoints: 5000, multiplier: 2, color: '#4f46e5' }
  ]
};

export const LoyaltyEngine = {
  getConfig(settings = {}) {
    const saved = settings?.loyaltyConfig || {};
    const tiers = Array.isArray(saved.tiers) && saved.tiers.length
      ? saved.tiers
      : DEFAULT_LOYALTY_CONFIG.tiers;
    return {
      ...DEFAULT_LOYALTY_CONFIG,
      ...saved,
      earnPerAmount: Math.max(1, Number(saved.earnPerAmount ?? DEFAULT_LOYALTY_CONFIG.earnPerAmount)),
      earnPoints: Math.max(0, Number(saved.earnPoints ?? DEFAULT_LOYALTY_CONFIG.earnPoints)),
      pointValue: Math.max(0, Number(saved.pointValue ?? DEFAULT_LOYALTY_CONFIG.pointValue)),
      minRedeemPoints: Math.max(0, Number(saved.minRedeemPoints ?? DEFAULT_LOYALTY_CONFIG.minRedeemPoints)),
      maxRedeemPct: Math.min(100, Math.max(0, Number(saved.maxRedeemPct ?? DEFAULT_LOYALTY_CONFIG.maxRedeemPct))),
      tiers: tiers.slice().sort((a, b) => Number(a.minPoints || 0) - Number(b.minPoints || 0))
    };
  },

  generateMemberCode() {
    const num = Math.floor(100000 + Math.random() * 900000);
    return `MBR-${num}`;
  },

  defaultPinFromPhone(phone = '') {
    const digits = String(phone || '').replace(/\D/g, '');
    if (digits.length >= 4) return digits.slice(-4);
    return String(Math.floor(1000 + Math.random() * 9000));
  },

  ensureMemberFields(customer = {}, cfg = DEFAULT_LOYALTY_CONFIG) {
    const c = { ...customer };
    if (!c.memberCode) c.memberCode = this.generateMemberCode();
    if (!c.memberPin) c.memberPin = this.defaultPinFromPhone(c.phone);
    c.isMember = c.isMember !== false;
    c.pointsBalance = Math.max(0, Math.round(Number(c.pointsBalance || 0)));
    c.lifetimePoints = Math.max(c.pointsBalance, Math.round(Number(c.lifetimePoints || 0)));
    c.lifetimeSpend = Math.max(0, Number(c.lifetimeSpend ?? c.totalSpent ?? 0));
    const tier = this.resolveTier(c.lifetimePoints, cfg);
    c.memberTier = tier.name;
    c.joinedDate = c.joinedDate || Utils.today();
    return c;
  },

  resolveTier(lifetimePoints = 0, cfg = DEFAULT_LOYALTY_CONFIG) {
    const pts = Math.max(0, Number(lifetimePoints || 0));
    const tiers = (cfg?.tiers || DEFAULT_LOYALTY_CONFIG.tiers)
      .slice()
      .sort((a, b) => Number(a.minPoints || 0) - Number(b.minPoints || 0));
    let matched = tiers[0] || DEFAULT_LOYALTY_CONFIG.tiers[0];
    for (const t of tiers) {
      if (pts >= Number(t.minPoints || 0)) matched = t;
    }
    const idx = tiers.findIndex(t => t.name === matched.name);
    const nextTier = idx >= 0 && idx < tiers.length - 1 ? tiers[idx + 1] : null;
    return {
      ...matched,
      nextTierName: nextTier?.name || null,
      pointsToNext: nextTier ? Math.max(0, Number(nextTier.minPoints || 0) - pts) : 0
    };
  },

  isPromoValidOnDate(promo, dateStr = Utils.today()) {
    if (!promo || promo.active === false) return false;
    const d = dateStr || Utils.today();
    if (promo.startDate && d < promo.startDate) return false;
    if (promo.endDate && d > promo.endDate) return false;
    return true;
  },

  calculateEarnPreview({ netSpend = 0, customer = null, selectedPromo = null, allPromos = [], date = Utils.today(), settings = {} }) {
    const cfg = this.getConfig(settings);
    const spend = Math.max(0, Number(netSpend || 0));
    if (!cfg.enabled || !customer || customer.isMember === false || spend <= 0) {
      return { basePoints: 0, tierMultiplier: 1, promoMultiplier: 1, promoBonus: 0, totalPoints: 0, appliedPromoNames: [], tierName: customer?.memberTier || 'Regular' };
    }

    const tier = this.resolveTier(customer.lifetimePoints || 0, cfg);
    const basePoints = Math.floor(spend / cfg.earnPerAmount) * cfg.earnPoints;
    const tierMultiplier = Math.max(1, Number(tier.multiplier || 1));

    // Check selected promo + any active auto-point promos
    const candidatePromos = [];
    if (selectedPromo && this.isPromoValidOnDate(selectedPromo, date)) {
      candidatePromos.push(selectedPromo);
    }
    for (const p of (allPromos || [])) {
      if (!this.isPromoValidOnDate(p, date)) continue;
      if (selectedPromo && p.id === selectedPromo.id) continue;
      const hasPointRule = Number(p.pointsMultiplier || 1) > 1 || Number(p.bonusPoints || 0) > 0;
      if (hasPointRule && p.autoApplyPoints !== false) {
        candidatePromos.push(p);
      }
    }

    let promoMultiplier = 1;
    let promoBonus = 0;
    const appliedPromoNames = [];

    for (const pr of candidatePromos) {
      if (spend < Number(pr.minSpend || 0)) continue;
      if (pr.targetTier && String(pr.targetTier).toLowerCase() !== String(tier.name).toLowerCase()) continue;
      const mult = Math.max(1, Number(pr.pointsMultiplier || 1));
      const bonus = Math.max(0, Math.round(Number(pr.bonusPoints || 0)));
      if (mult > promoMultiplier) promoMultiplier = mult;
      if (bonus > 0) promoBonus += bonus;
      if (mult > 1 || bonus > 0) appliedPromoNames.push(pr.name || pr.code);
    }

    const totalPoints = Math.max(0, Math.round(basePoints * tierMultiplier * promoMultiplier) + promoBonus);
    return {
      basePoints,
      tierMultiplier,
      promoMultiplier,
      promoBonus,
      totalPoints,
      appliedPromoNames,
      tierName: tier.name
    };
  },

  validateRedemption({ requestedPoints = 0, customer = null, payableAmount = 0, settings = {} }) {
    const cfg = this.getConfig(settings);
    const req = Math.max(0, Math.floor(Number(requestedPoints || 0)));
    if (!cfg.enabled || !customer || customer.isMember === false || req <= 0 || cfg.pointValue <= 0) {
      return { validPoints: 0, discountAmount: 0, maxAllowedPoints: 0, reason: '' };
    }

    const balance = Math.max(0, Math.floor(Number(customer.pointsBalance || 0)));
    const maxCashByPct = Math.floor(Math.max(0, Number(payableAmount || 0)) * (cfg.maxRedeemPct / 100));
    const maxPtsByBill = Math.floor(maxCashByPct / cfg.pointValue);
    const maxAllowedPoints = Math.max(0, Math.min(balance, maxPtsByBill));

    if (req < cfg.minRedeemPoints) {
      return { validPoints: 0, discountAmount: 0, maxAllowedPoints, reason: `Minimum ${cfg.minRedeemPoints} pts required` };
    }

    const validPoints = Math.min(req, maxAllowedPoints);
    const discountAmount = Math.round(validPoints * cfg.pointValue);
    return { validPoints, discountAmount, maxAllowedPoints, reason: '' };
  },

  async applySalePoints({ sale, customerId, pointsEarned = 0, pointsRedeemed = 0, redeemDiscount = 0, promoNote = '', settings = {} }) {
    if (!customerId) return null;
    const customers = await DB.getAll('customers');
    const raw = customers.find(c => c.id === customerId);
    if (!raw || raw.isMember === false) return null;

    const cfg = this.getConfig(settings);
    const cust = this.ensureMemberFields(raw, cfg);
    const earn = Math.max(0, Math.round(Number(pointsEarned || 0)));
    const redeem = Math.max(0, Math.round(Number(pointsRedeemed || 0)));

    cust.pointsBalance = Math.max(0, cust.pointsBalance - redeem + earn);
    cust.lifetimePoints = Math.max(0, cust.lifetimePoints + earn);
    cust.lifetimeSpend = Math.max(0, Number(cust.lifetimeSpend || 0) + Number(sale?.grandTotal || 0));
    cust.totalSpent = cust.lifetimeSpend;
    cust.memberTier = this.resolveTier(cust.lifetimePoints, cfg).name;
    await DB.save('customers', cust);

    const date = sale?.date || Utils.today();
    const refNo = sale?.invoiceNo || sale?.id || '';

    if (redeem > 0) {
      await DB.save('pointsLedger', {
        date,
        createdAt: new Date().toISOString(),
        customerId: cust.id,
        customerName: cust.name,
        memberCode: cust.memberCode,
        refNo,
        type: 'REDEEM',
        points: -redeem,
        balanceAfter: cust.pointsBalance,
        amountValue: Number(redeemDiscount || 0),
        note: `Redeemed on ${refNo} (-${Utils.formatMoney(redeemDiscount)})`
      });
    }

    if (earn > 0) {
      await DB.save('pointsLedger', {
        date,
        createdAt: new Date().toISOString(),
        customerId: cust.id,
        customerName: cust.name,
        memberCode: cust.memberCode,
        refNo,
        type: 'EARN',
        points: earn,
        balanceAfter: cust.pointsBalance,
        amountValue: Number(sale?.grandTotal || 0),
        note: promoNote ? `Earned on ${refNo} (${promoNote})` : `Earned on ${refNo}`
      });
    }

    return cust;
  },

  async reverseSalePoints(sale, settings = {}) {
    if (!sale?.customerId) return null;
    const earned = Math.max(0, Math.round(Number(sale.pointsEarned || 0)));
    const redeemed = Math.max(0, Math.round(Number(sale.pointsRedeemed || 0)));
    if (!earned && !redeemed) return null;

    const customers = await DB.getAll('customers');
    const raw = customers.find(c => c.id === sale.customerId);
    if (!raw) return null;

    const cfg = this.getConfig(settings);
    const cust = this.ensureMemberFields(raw, cfg);
    cust.pointsBalance = Math.max(0, cust.pointsBalance - earned + redeemed);
    cust.lifetimePoints = Math.max(0, cust.lifetimePoints - earned);
    cust.lifetimeSpend = Math.max(0, Number(cust.lifetimeSpend || 0) - Number(sale.grandTotal || 0));
    cust.totalSpent = cust.lifetimeSpend;
    cust.memberTier = this.resolveTier(cust.lifetimePoints, cfg).name;
    await DB.save('customers', cust);

    const ledger = await DB.getAll('pointsLedger');
    for (const row of ledger.filter(x => x.refNo === sale.invoiceNo && x.customerId === cust.id)) {
      await DB.remove('pointsLedger', row.id);
    }
    return cust;
  },

  async manualAdjustPoints({ customerId, delta = 0, reason = '', settings = {} }) {
    const pts = Math.round(Number(delta || 0));
    if (!customerId || !pts) throw new Error('Enter non-zero points amount');
    const customers = await DB.getAll('customers');
    const raw = customers.find(c => c.id === customerId);
    if (!raw) throw new Error('Customer not found');

    const cfg = this.getConfig(settings);
    const cust = this.ensureMemberFields(raw, cfg);
    cust.pointsBalance = Math.max(0, cust.pointsBalance + pts);
    if (pts > 0) cust.lifetimePoints += pts;
    cust.memberTier = this.resolveTier(cust.lifetimePoints, cfg).name;
    await DB.save('customers', cust);

    const entry = await DB.save('pointsLedger', {
      date: Utils.today(),
      createdAt: new Date().toISOString(),
      customerId: cust.id,
      customerName: cust.name,
      memberCode: cust.memberCode,
      refNo: Utils.genDocNo('PTS'),
      type: pts > 0 ? 'BONUS' : 'ADJUST',
      points: pts,
      balanceAfter: cust.pointsBalance,
      amountValue: 0,
      note: String(reason || (pts > 0 ? 'Manual Bonus Points' : 'Manual Deduction')).trim()
    });

    await Audit.log('POINTS_ADJUSTED', 'customers', `${cust.name} (${cust.memberCode}): ${pts > 0 ? '+' : ''}${pts} pts`);
    return { customer: cust, entry };
  }
};
// === END OF loyalty-engine.js ===