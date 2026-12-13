"""Build an Excel scenario model, a PNG chart sheet and a CSV. Python 3.10+."""
from math import exp, log, sqrt, isclose
from statistics import NormalDist
import csv
import xlsxwriter
import matplotlib.pyplot as plt

cdf = NormalDist().cdf
K, R, VOL, LIFE = 16, .045, 1.5, .624


def black76(forward, years, vol=VOL, strike=K, rate=R):
    if min(forward, strike) <= 0 or min(years, vol) < 0:
        raise ValueError("Use positive forward and strike, nonnegative time and volatility")
    discount = exp(-rate * years)
    width = vol * sqrt(years)
    if not width:
        return discount * max(forward - strike, 0)
    d1 = log(forward / strike) / width + width / 2
    return discount * (forward * cdf(d1) - strike * cdf(d1 - width))


def proxy(level, years):
    return black76(level * exp(R * years), years)


def path():
    initial = proxy(16, LIFE)
    for i in range(168):
        level = 16 + .5 * min(i, 158-i)
        years = LIFE - .0025 * i
        call = proxy(level, years)
        yield i, level, years, years*365, call, call/initial-1


def checks():
    assert black76(20, 0) == 4 and black76(12, 0) == 0
    assert isclose(black76(20, 1, 0), 4*exp(-R))
    assert black76(16, .5, .8) < black76(16, .5, 1.2)
    assert isclose(proxy(16, LIFE), 7.267615362, abs_tol=.00001)
    assert isclose(list(path())[-1][4], 1.85010093, abs_tol=.00001)
    for f in range(8, 61):
        value = black76(f, .5)
        assert exp(-R*.5)*max(f-K, 0) <= value <= f*exp(-R*.5)
        assert value < black76(f+1, .5)


def formula(f, t, v):
    # f is either a direct forward or the original zero-yield cost-of-carry proxy.
    width = f"({v}*SQRT({t}))"
    d = f"(LN({f}/Inputs!$B$4)/{width}+{width}/2)"
    intrinsic = f"MAX({f}-Inputs!$B$4,0)"
    value = f"{f}*NORMSDIST({d})-Inputs!$B$4*NORMSDIST({d}-{width})"
    return f"=EXP(-Inputs!$B$5*{t})*IF(OR({t}=0,{v}=0),{intrinsic},{value})"


def workbook(rows, headers):
    with xlsxwriter.Workbook("VIX_Lab.xlsx") as book:
        inputs, series, grid = [book.add_worksheet(n) for n in ("Inputs","Path","Sensitivity")]
        head = book.add_format(dict(bg_color="#122D46", font_color="white", bold=True))
        def fmt(pattern, editable=False):
            return book.add_format(dict(num_format=pattern, font_color="#006EA6" if editable else "#152E44",
                                        bg_color="#E4F4FF" if editable else "#F1F6F6"))
        num, pct = fmt("0.0000"), fmt("0.0%")
        fmt_level = fmt("0.00",True)
        for sheet in (inputs, series, grid):
            sheet.hide_gridlines(2)
            sheet.set_column("A:H", 18)
            sheet.freeze_panes(3, 1)
            sheet.set_row(0, 26)
        inputs.set_column("A:A", 26)
        inputs.set_column("C:C", 75)
        inputs.merge_range("A1:C1","VIX   /   EUROPEAN CALL                                      SCENARIO LAB",head)
        inputs.write_row("A3",["Assumption","Edit blue cells","How to read the model"],head)
        settings = [("Strike",K,"0.00","Shared across both models"),
                    ("Annual rate",R,"0.00%","Flat continuously compounded rate"),
                    ("Annual volatility",VOL,"0.0%","Volatility of the modeled underlying, independent of its level"),
                    ("Starting years",LIFE,"0.0000","Path steps by 0.0025 years and stops aging at zero"),
                    ("Forward",16,"0.00","Illustrative expiry-matched forward for the single quote below"),
                    ("Days remaining",90,"0","Also sets the maturity for the Sensitivity table")]
        for i,(label,val,pattern,note) in enumerate(settings,4):
            inputs.write(f"A{i}",label)
            inputs.write(f"B{i}",val,fmt(pattern,True))
            inputs.write(f"C{i}",note)
            if i != 5:
                inputs.data_validation(f"B{i}",dict(validate="decimal",criteria=">" if i in (4,8) else ">=",value=0))
        inputs.write("A11","Black-76 call",head)
        inputs.write_formula("B11",formula("B8","(B9/365)","B6"),num,black76(16,90/365))
        inputs.write("C11","Premium in index points. Illustrative inputs only.")
        inputs.write("A13","Path",head)
        inputs.write("C13","Original spot proxy. Change is relative to the first model premium.")
        inputs.write("A14","Sensitivity",head)
        inputs.write("C14","Black-76 holds maturity fixed and varies the forward and volatility.")
        series.merge_range("A1:F1","01   /   ORIGINAL ZERO-YIELD BLACK-SCHOLES SCENARIO",head)
        series.write_row("A3",headers,head)
        for r,row in enumerate(rows,4):
            series.write_number(r-1,0,row[0])
            series.write_number(r-1,1,row[1],fmt_level)
            exprs = [f"=MAX(0,Inputs!$B$7-A{r}*0.0025)", f"=365*C{r}",
                     formula(f"(B{r}*EXP(Inputs!$B$5*C{r}))",f"C{r}","Inputs!$B$6"),
                     f'=IF($E$4=0,"",E{r}/$E$4-1)']
            for j,expr in enumerate(exprs,2):
                series.write_formula(r-1,j,expr,pct if j==5 else num,row[j])
        grid.merge_range("A1:F1","02   /   FORWARD CALL VALUE BY VOLATILITY   •   INDEX POINTS",head)
        grid.write("A3","Forward",head)
        for j,vol in enumerate([.5,.75,1,1.25,1.5],1):
            grid.write_number(2,j,vol,pct)
            for r,f in enumerate(range(8,41),4):
                grid.write_number(r-1,0,f)
                grid.write_formula(r-1,j,formula(f"A{r}","(Inputs!$B$9/365)",f"{chr(65+j)}$3"),
                                   num,black76(f,90/365,vol))
        grid.conditional_format("B4:F36",dict(type="2_color_scale",min_color="#F1FAFA",max_color="#49B5AA"))
        for sheet,cell,title,cols,end in [(series,"H3","Premium by scenario step",[4],170),
                                          (series,"H21","Change from first premium",[5],170),
                                          (grid,"H3","Premium by forward level",[1,3,5],35)]:
            chart = book.add_chart({"type":"line"})
            for col,color in zip(cols,["#087E82","#CA692C","#345197"]):
                n = sheet.get_name()
                chart.add_series({"name":f"{[0,50,75,100,125,150][col]}%" if sheet==grid else title,
                                  "categories":[n,3,0,end,0],"values":[n,3,col,end,col],
                                  "line":{"color":color,"width":2.5}})
            chart.set_title({"name":title})
            if len(cols)==1:
                chart.set_legend({"none":True})
            sheet.insert_chart(cell,chart)


def dashboard(rows):
    navy, teal, orange = "#152E48","#007D79","#C65D28"
    fig, axes = plt.subplots(2,2,figsize=(13,8))
    fig.subplots_adjust(top=.81,bottom=.12,left=.075,right=.96,hspace=.57,wspace=.24)
    fig.text(.06,.925,"VIX call scenarios",fontsize=25,weight="bold",color=navy)
    fig.text(.06,.875,"STRIKE 16     /     RATE 4.5%     /     PREMIUM IN INDEX POINTS     /     ILLUSTRATIVE INPUTS",color=teal,weight="bold")
    a,b,c,d = axes.flat
    for ax,title in zip(axes.flat,["01   Original call premium","02   Same level, less time remaining",
                                    "03   Forward sensitivity at 90 days","04   Time remaining at a fixed forward"]):
        ax.set_title(title,loc="left",weight="bold",color=navy,pad=12)
        ax.spines[:].set_visible(False)
        ax.grid(axis="y",alpha=.22)
        ax.tick_params(length=0,colors=navy)
    a.plot([r[4] for r in rows],color=teal,lw=2.6)
    a.set_xlabel("Scenario step")
    for i in (0,79,167):
        a.annotate(f"{rows[i][4]:.2f}",(i,rows[i][4]),xytext=(-8,7),textcoords="offset points")
    a.set_ylim(0,48)
    for part,label,color in [(rows[:80],"Rising",teal),(rows[79:],"Falling",orange)]:
        b.plot([r[1] for r in part],[r[4] for r in part],label=label,color=color,lw=2.5)
    b.set_xlim(12,28)
    b.set_ylim(0,20)
    b.set_xlabel("Scenario level  •  detail from 12 to 28")
    for vol,color in zip([.5,1,1.5],[navy,orange,teal]):
        c.plot(range(8,33),[black76(f,90/365,vol) for f in range(8,33)],label=f"{vol:.0%} vol",color=color,lw=2.3)
    c.set_xlabel("Expiry-matched forward")
    for f,color in zip([12,16,20],[navy,orange,teal]):
        d.plot(range(229),[black76(f,t/365) for t in range(229)],label=f"F = {f}",color=color,lw=2.3)
    d.set_xlabel("Days to expiry")
    for ax in (b,c,d):
        ax.legend(frameon=False,loc="upper left",fontsize=9)
    fig.text(.06,.028,"Top panels use the original spot proxy. Bottom panels use Black-76. Volatility is 150% unless indicated.",color=navy)
    fig.savefig("VIX_Charts.png",dpi=150)
    plt.close(fig)


if __name__ == "__main__":
    checks()
    rows = list(path())
    headers = ["Step","Level","Years","Days","Call points","Premium change"]
    with open("scenarios.csv","w",newline="") as out:
        writer = csv.writer(out)
        writer.writerow(headers)
        writer.writerows(rows)
    workbook(rows, headers)
    dashboard(rows)
