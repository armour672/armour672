# -*- coding: utf-8 -*-
"""
النموذج المالي — مصدر واحد للحقيقة.
كل رقم اقتصادي في المستند يُشتق من هذا الملف، ولا يُكتب يدويًا.

المنطق:
  التكاليف الثابتة تُدفع سنويًا بغض النظر عن الساعات (إيجار، تأمين، طاقم، إدارة).
  التكاليف المتغيرة تتبع ساعة الطيران (وقود، صيانة، مناولة).
  برنامج المسيّرات يُعامَل كخط مساهمة مستقل: إيراد ناقص تكلفة تشغيل.
"""
from dataclasses import dataclass

# ---------------------------------------------------------------- الافتراضات
HOURS_MONTH = 45
HOURS_YEAR = HOURS_MONTH * 12                     # 540

# ---- التكاليف الثابتة السنوية (أصل واحد: مروحية خفيفة مستأجرة)
FIXED_HELI = {
    "إيجار الأصل (استئجار جاف)":        252_000,   # 21,000 $/شهر
    "التأمين (بدن + مسؤولية + حرب)":    216_000,   # 18,000 $/شهر — سوق سودان
    "الطاقم (طياران + فني)":            300_000,   # 25,000 $/شهر
    "الإدارة والتشغيل الأرضي والامتثال": 180_000,   # 15,000 $/شهر
}

# ---- التكاليف المتغيرة لكل ساعة طيران
VARIABLE_HELI = {
    "الوقود (150 لترًا × 1.35 $)":      203,
    "الصيانة والقطع (احتياطي)":          340,
    "مناولة ورسوم ملاحية":              130,
}

# ---- برنامج المسيّرات (سنوي، خط مستقل)
UAV_REVENUE = 180_000
UAV_COST = 120_000          # إطفاء وحدتين + مشغّلان + معالجة بيانات
UAV_CONTRIBUTION = UAV_REVENUE - UAV_COST

PRICE_HOUR = 3_400
MIN_CONTRACT_HOURS = 30     # الحد الأدنى التعاقدي الشهري

# ---- رأس مال المرحلة الأولى (ما يُصرف قبل أول دولار إيراد)
PHASE1_CAPEX_ITEMS = {
    "إيجار الأصل — سنة مقدّمة":                  252_000,
    "التأمين — سنة مقدّمة":                      216_000,
    "وديعة الطاقم (50% من التكلفة السنوية)":     150_000,
    "وديعة الإدارة والتشغيل الأرضي (50%)":        90_000,
    "برنامج المسيّرات — تأسيس":                  120_000,
    "تأسيس الشركة والتراخيص الأولية":            250_000,
}
PHASE1_CAPEX = sum(PHASE1_CAPEX_ITEMS.values())   # 1,078,000

# ---- سيناريو الإقلاع: أول ثلاثة أشهر على 60% من الساعات المخططة
RAMP_MONTHS = 3
RAMP_LOAD = 0.60


# ---------------------------------------------------------------- المحرّك
def fixed_total(fixed=None):
    return sum((fixed or FIXED_HELI).values())


def var_per_hour(variable=None):
    return sum((variable or VARIABLE_HELI).values())


@dataclass
class Unit:
    hours_year: int
    price: float = PRICE_HOUR
    fixed: dict = None
    variable: dict = None
    uav_revenue: float = UAV_REVENUE
    uav_cost: float = UAV_COST

    @property
    def f(self):    return fixed_total(self.fixed)
    @property
    def vph(self):  return var_per_hour(self.variable)
    @property
    def v(self):    return self.vph * self.hours_year
    @property
    def rev_flight(self): return self.hours_year * self.price
    @property
    def revenue(self):    return self.rev_flight + self.uav_revenue
    @property
    def total_cost(self): return self.f + self.v + self.uav_cost
    @property
    def ebitda(self):     return self.revenue - self.total_cost
    @property
    def margin(self):     return self.ebitda / self.revenue
    @property
    def cost_per_h(self): return self.total_cost / self.hours_year
    @property
    def cash_break_even_h(self):
        """ساعة التعادل: تغطية الثابت + صافي المسيّرات"""
        return (self.f - (self.uav_revenue - self.uav_cost)) / (self.price - self.vph)


BASE = Unit(HOURS_YEAR)
BE = BASE.cash_break_even_h

# ---- مسار ثلاث سنوات (كل سنة بمحرّكها)
FIXED_Y2 = {**{k: v for k, v in FIXED_HELI.items()},
            "إيجار الأصل (استئجار جاف)":        504_000,
            "التأمين (بدن + مسؤولية + حرب)":    372_000,
            "الطاقم (طياران + فني)":            560_000,
            "الإدارة والتشغيل الأرضي والامتثال": 300_000}
FIXED_Y3 = {"إيجار الأصل (استئجار جاف)":        756_000,
            "التأمين (بدن + مسؤولية + حرب)":    560_000,
            "الطاقم (طياران + فني)":            820_000,
            "الإدارة والتشغيل الأرضي والامتثال": 430_000}

YEARS = [
    ("السنة الأولى",  Unit(540,  fixed=FIXED_HELI, uav_revenue=180_000, uav_cost=120_000)),
    ("السنة الثانية", Unit(1_080, fixed=FIXED_Y2,  uav_revenue=360_000, uav_cost=235_000)),
    ("السنة الثالثة", Unit(1_800, fixed=FIXED_Y3,  uav_revenue=560_000, uav_cost=360_000)),
]


# ---------------------------------------------------------------- الاسترداد
def monthly_cash_series(horizon_months=48):
    """
    تدفق نقدي شهري مبني على مسار السنوات الثلاث، مع سيناريو إقلاع
    (أول ثلاثة أشهر على 60% من الساعات المخططة).
    يعيد قائمة (رقم الشهر، الإيراد، التكلفة، EBITDA الشهري، التراكمي).
    """
    rows, cum = [], -PHASE1_CAPEX
    m = 0
    for yi, (_name, u) in enumerate(YEARS):
        for j in range(12):
            m += 1
            if m > horizon_months:
                return rows
            frac = RAMP_LOAD if (yi == 0 and j < RAMP_MONTHS) else 1.0
            h = u.hours_year / 12 * frac
            rev = h * u.price + u.uav_revenue / 12
            cost = u.f / 12 + u.vph * h + u.uav_cost / 12
            ebitda = rev - cost
            cum += ebitda
            rows.append((m, rev, cost, ebitda, cum))
    return rows


def payback_month():
    """أول شهر يصبح فيه التدفق النقدي التراكمي صفرًا أو موجبًا."""
    for m, _r, _c, _e, cum in monthly_cash_series():
        if cum >= 0:
            return m
    return None


PAYBACK = payback_month()

# ---------------------------------------------------------------- تنسيق
LRM = "\u200e"          # علامة يسار-إلى-يمين: تُبقي إشارة السالب ملتصقة بالرقم


def _neg(x):
    return x < 0


def d0(x):
    """رقم صحيح بفواصل الآلاف، والإشارة السالبة في مكانها الصحيح داخل نص عربي."""
    return f"{LRM}−{abs(x):,.0f}" if _neg(x) else f"{abs(x):,.0f}"


def m2(x):
    """مبلغ بالمليون دولار."""
    v = f"{LRM}−{abs(x)/1_000_000:.2f} م$" if _neg(x) else f"{abs(x)/1_000_000:.2f} م$"
    return v


def pc(x):
    """نسبة مئوية."""
    v = f"{LRM}−{abs(x)*100:.0f}%" if _neg(x) else f"{abs(x)*100:.0f}%"
    return v


def mn(x, dec=1):
    """مبلغ بالمليون دولار بخانة عشرية واحدة — للعناوين والمؤشرات."""
    return f"{abs(x)/1_000_000:.{dec}f}"


if __name__ == "__main__":
    print("=== التكلفة لكل ساعة عند 540 ساعة ===")
    for k, val in FIXED_HELI.items():
        print(f"  {k:38} {val/HOURS_YEAR:8.0f} $")
    for k, val in VARIABLE_HELI.items():
        print(f"  {k:38} {val:8.0f} $")
    print(f"  {'ثابت':38} {fixed_total()/HOURS_YEAR:8.0f} $/ساعة")
    print(f"  {'متغير':38} {var_per_hour():8.0f} $/ساعة")
    print(f"  {'الإجمالي':38} {BASE.cost_per_h:8.0f} $/ساعة")

    print(f"\n=== الأساس (540 ساعة) ===")
    print(f"  إيراد الطيران      {d0(BASE.rev_flight):>12}")
    print(f"  إيراد المسيّرات    {d0(UAV_REVENUE):>12}")
    print(f"  إجمالي الإيراد     {d0(BASE.revenue):>12}")
    print(f"  التكلفة الكاملة    {d0(BASE.total_cost):>12}")
    print(f"  EBITDA             {d0(BASE.ebitda):>12}   ({pc(BASE.margin)})")

    print(f"\n=== التعادل ===")
    print(f"  {BE:.0f} ساعة/سنة = {BE/12:.1f} ساعة/شهر")
    print(f"  الحد التعاقدي الأدنى {MIN_CONTRACT_HOURS} ساعة/شهر = {MIN_CONTRACT_HOURS*12} ساعة/سنة")
    above = Unit(MIN_CONTRACT_HOURS*12)
    print(f"  عند الحد الأدنى: EBITDA {d0(above.ebitda)} ({pc(above.margin)})")

    print(f"\n=== مسار ثلاث سنوات ===")
    cum = 0
    for name, u in YEARS:
        cum += u.ebitda
        print(f"  {name}: {u.hours_year:5} ساعة | إيراد {m2(u.revenue):>9} | "
              f"تكلفة {m2(u.total_cost):>9} | EBITDA {m2(u.ebitda):>9} ({pc(u.margin):>4}) | تراكمي {m2(cum):>9}")

    print(f"\n=== حساسية الساعات ===")
    for h in (720, 540, 360, 300, BE):
        u = Unit(int(h))
        print(f"  {h:5.0f} ساعة/سنة ({h/12:4.1f}/شهر)  هامش {pc(u.margin):>4}  EBITDA {d0(u.ebitda):>10}")

    print(f"\n=== حساسية السعر (540 ساعة) ===")
    for p in (3000, 3200, 3400, 3600, 3800):
        u = Unit(HOURS_YEAR, price=p)
        print(f"  {p} $/ساعة  هامش {pc(u.margin):>4}  EBITDA {d0(u.ebitda):>10}")


    print(f"\n=== رأس مال المرحلة الأولى ===")
    for k, v in PHASE1_CAPEX_ITEMS.items():
        print(f"  {k:44} {v:>10,} $")
    print(f"  {'الإجمالي':44} {PHASE1_CAPEX:>10,} $")

    print(f"\n=== الاسترداد (مع سيناريو إقلاع {int(RAMP_LOAD*100)}% لأول {RAMP_MONTHS} أشهر) ===")
    for m, rev, cost, e, cum in monthly_cash_series():
        if m in (1, 3, 6, 9, 12, 15, 18, 21, 24, 36):
            print(f"  الشهر {m:2}: إيراد {rev:>10,.0f} | تكلفة {cost:>10,.0f} | "
                  f"EBITDA {e:>9,.0f} | تراكمي {cum:>12,.0f}")
    print(f"  استرداد رأس المال: الشهر {PAYBACK}")
