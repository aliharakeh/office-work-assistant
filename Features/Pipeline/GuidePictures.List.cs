using System.Collections.Generic;

namespace OfficeWorkAssistant.Features.Pipeline
{
    // What the pictures show, one line for each ready-made option: "id = parts", with " > " for an arrow and " & " for a space.
    // A table has " / " between rows, | between cells and ¶ for a line break; "A=" and "B=" name its file. A letter and a colon
    // before a cell give its look: g stays or new, x removed, b chosen by the user, p from file B, y changed or yellow,
    // r red, o orange, h header, n a note without a box; B bold, c centred, R red text, H G D s the colours of a format.
    // ~ is a row of days and @ a chart. Keep a picture under some 220 pixels, or it is shown smaller.
    public static partial class GuidePictures
    {
        const string List = @"
legend = g:stays or new|n: |x:removed|n: |b:you choose|n: |y:changed|n: |p:from file B

compare-a-only = A=g:Ann / Bob / Cy & B=p:Bob / p:Cy / p:Dee > g:Ann
compare-b-only = A=Ann / Bob / Cy & B=p:Bob / p:Cy / g:Dee > g:Dee
compare-both = A=Ann / g:Bob / g:Cy & B=p:Bob / p:Cy / p:Dee > g:Bob / g:Cy
compare-side = A=Ann|1 / Bob|2 & B=p:Bob|p:Oslo / p:Cy|p:Rome > Bob|2|p:Bob|p:Oslo
compare-not-both = A=g:Ann / Bob & B=p:Bob / g:Cy > g:Ann|n:only A / g:Cy|n:only B
compare-marked = A=Ann / Bob & B=p:Bob / p:Cy > Ann|n:only A / Bob|n:both / p:Cy|n:only B
compare-changed = A=Ann|5 / Bob|y:7 & B=p:Ann|p:5 / p:Bob|y:8 > Bob|y:7|y:8
compare-changed-by = A=Ann|5 / Bob|y:7 & B=p:Ann|p:5 / p:Bob|y:9 > Bob|y:7|y:9|g:+2
compare-one = A=b:Price / 5 / y:7 & B=b:Price / p:5 / y:9 > h:old|h:new|h:diff / y:7|y:9|g:+2
compare-near = A=5.00 / y:7.00 & B=p:5.01 / y:9.00 > y:7.00|y:9.00|g:+2
compare-same = A=g:Ann|g:5 / Bob|7 & B=p:Ann|p:5 / p:Bob|p:8 > g:Ann|g:5
compare-report = A=Ann|5 / Bob|7 & B=p:Bob|p:8 / p:Cy|p:9 > Ann|n:only A / Bob|n:changed / p:Cy|n:only B
compare-several = A=g:Ann / Bob & B=p:Ann / p:Ann / p:Bob > g:Ann
compare-by-row = A=n:1|5 / n:2|y:7 / n:3|9 & B=n:1|p:5 / n:2|y:8 / n:3|p:9 > n:2|y:7|y:8
own-Compare-Compare = @own

fill-one = A=a1 / a2 & B=p:a2|p:Oslo / p:a1|p:Rome > a1|p:Rome / a2|p:Oslo
fill-some = A=a1 / a2 & B=p:a1|p:Rome|x:IT|p:5 / p:a2|p:Oslo|x:NO|p:7 > a1|p:Rome|p:5 / a2|p:Oslo|p:7
fill-all = A=a1 / a2 & B=p:a1|p:Rome|p:IT|p:5 / p:a2|p:Oslo|p:NO|p:7 > a1|p:Rome|p:IT|p:5 / a2|p:Oslo|p:NO|p:7
fill-inner = A=a1 / a2 / a3 & B=p:a1|p:Rome / p:a2|p:Oslo > a1|p:Rome / a2|p:Oslo / x:a3|x:
fill-text = A=a1 / a3 & B=p:a1|p:Rome / p:a2|p:Oslo > a1|p:Rome / a3|b:Not found
fill-last = A=a1 & B=p:a1|p:5 / p:a1|p:6 / p:a1|g:8 > a1|g:8
fill-update = A=a1|5 / a3|7 & B=p:a1|p:9 / p:a2|p:4 > a1|p:9 / a3|7
fill-empty = A=a1|5 / a2| & B=p:a1|p:9 / p:a2|p:4 > a1|5 / a2|p:4
fill-refresh = A=a1|5|Oslo / a2|7|Bonn & B=p:a1|p:9|p:Rome > a1|p:9|p:Rome / a2|7|Bonn
fill-gaps = A=a1||Oslo / a2|7| & B=p:a1|p:9|p:Rome / p:a2|p:4|p:Lima > a1|p:9|Oslo / a2|7|p:Lima
fill-sync = A=a1|5 / a2|7 & B=p:a2|p:9 / p:a3|p:4 > a1|5 / a2|p:9 / p:a3|p:4
fill-exists = A=Ann / Bob & B=p:Ann / p:Cy > Ann|g:Yes / Bob|r:No
fill-count = A=Ann / Bob & B=p:Ann / p:Ann / p:Bob > Ann|g:2 / Bob|g:1
fill-total = A=Ann / Bob & B=p:Ann|p:5 / p:Ann|p:4 / p:Bob|p:7 > Ann|g:9 / Bob|g:7
fill-average = A=Ann / Bob & B=p:Ann|p:4 / p:Ann|p:8 / p:Bob|p:7 > Ann|g:6 / Bob|g:7
fill-latest = A=Ann & B=p:Ann|p:3 Jan / p:Ann|g:9 May / p:Ann|p:2 Feb > Ann|g:9 May
fill-earliest = A=Ann & B=p:Ann|p:9 May / p:Ann|g:3 Jan / p:Ann|p:2 Feb > Ann|g:3 Jan
fill-largest = A=Ann & B=p:Ann|p:5 / p:Ann|g:90 / p:Ann|p:40 > Ann|g:90
fill-smallest = A=Ann & B=p:Ann|p:40 / p:Ann|g:5 / p:Ann|p:90 > Ann|g:5
fill-list = A=Ann / Bob & B=p:Ann|p:x1 / p:Bob|p:x2 / p:Ann|p:x3 > Ann|g:x1, x3 / Bob|g:x2
fill-times = A=Tea|3 & B=p:Tea|p:5 > 3|n:×|p:5|n:=|g:15
fill-minus = A=Tea|90 & B=p:Tea|p:70 > 90|n:−|p:70|n:=|g:20
fill-share = A=Ann|30 & B=p:Ann|p:40 > 30|n:of|p:40|n:=|g:75 %
fill-left = A=Ann|100 & B=p:Ann|p:30 / p:Ann|p:20 > 100|n:−|p:50|n:=|g:50
fill-band = A=70 / 250 & B=p:0|p:none / p:100|p:5 % / p:500|p:9 % > 70|p:none / 250|p:5 %
fill-keyword = A=Taxi home & B=p:taxi|p:Travel / p:lunch|p:Food > Taxi home|p:Travel
fill-by-row = A=n:1|Ann / n:2|Bob & B=n:1|p:Oslo / n:2|p:Rome > Ann|p:Oslo / Bob|p:Rome
own-Fill-Lookup = @own

rows-all = A=Ann|5 & B=p:Ann|p:5 / p:Cy|p:9 > Ann|5 / p:Ann|p:5 / p:Cy|p:9
rows-all-columns = A=Ann|5 / Bob|7 & B=p:Cy|p:9|p:Rome > Ann|5| / Bob|7| / p:Cy|p:9|p:Rome
rows-new = A=Ann|5 / Bob|7 & B=x:Bob|x:7 / p:Cy|p:9 > Ann|5 / Bob|7 / p:Cy|p:9
rows-new-columns = A=Ann|5 / Bob|7 & B=x:Bob|x:7|x:Oslo / p:Cy|p:9|p:Rome > Ann|5| / Bob|7| / p:Cy|p:9|p:Rome
rows-map = A=h:Name / Ann & B=b:Client / p:Cy > h:Name / Ann / p:Cy
own-AddRows-AddRows = @own

keep-values = b:Open & g:Ann|g:Open / x:Bob|x:Closed / g:Cy|g:Open
remove-values = b:Closed & g:Ann|g:Open / x:Bob|x:Closed / g:Cy|g:Open
keep-two-values = b:Open|b:North & g:Open|g:North / x:Open|x:South / x:Closed|x:North
keep-contains = b:...oil... & g:Olive oil / x:Bread / g:Oil filter
remove-contains = b:...test... & x:Test 1 / g:Order 7 / x:My test
keep-starts = b:AB... & g:AB-12 / x:CD-34 / g:AB-56
keep-ends = b:...x.com & g:ann@x.com / x:bob@y.com / g:cy@x.com
keep-above = b:≥ 100 & g:250 / x:40 / g:100
keep-below = b:≤ 100 & x:250 / g:40 / g:100
keep-between = b:10 to 50 & x:5 / g:42 / x:90
keep-negative = x:12 / g:-5 / x:0
remove-zero = g:Ann|g:5 / x:Bob|x:0 / x:Cy|x:
keep-missing = x:Ann|x:Oslo / g:Bob|r: / x:Cy|x:Rome
keep-complete = g:Ann|g:Oslo / x:Bob|x: / g:Cy|g:Rome
remove-empty = g:Ann|g:5 / x:|x: / g:Cy|g:9
keep-not-number = x:12 / g:n/a / x:7.5
keep-not-date = x:9 May / g:soon / x:3 Jun
keep-differ = x:5|n:=|x:5 / g:7|n:≠|g:9 / x:3|n:=|x:3
keep-equal = g:5|n:=|g:5 / x:7|n:≠|x:9 / g:3|n:=|g:3
keep-larger = g:9|n:>|g:7 / x:5|n:<|x:8 / x:3|n:=|x:3
own-Rows-Filter = @own

date-overdue = ~##########T..........
date-overdue-open = ~#######T..... & g:Open / x:Done
date-older = ~#######...T....... & b:3 days
date-next = ~.......O###....... & b:3 days
date-last = ~.......###O....... & b:3 days
date-today = ~..........O..........
date-future = ~..........T##########
date-this-week = ~.......|##O####|.......
date-last-week = ~#######|..T....|.......
date-next-week = ~.......|..T....|#######
date-this-month = May|g:June|July / n:|b:today|n:
date-last-month = g:May|June|July / n:|b:today|n:
date-next-month = May|June|g:July / n:|b:today|n:
date-this-year = 2025|g:2026|2027 / n:|b:today|n:
date-last-year = g:2025|2026|2027 / n:|b:today|n:
date-between = x:1 May|g:9 May|g:20 May|x:3 Jun / n:|b:from|b:to|n:
date-before = g:1 May|g:9 May|x:20 May|x:3 Jun / n:|n:|b:before|n:
date-from = x:1 May|x:9 May|g:20 May|g:3 Jun / n:|n:|b:from|n:
date-none = x:Ann|x:9 May / g:Bob|g: / x:Cy|x:3 Jun

dup-rows = g:Ann|g:5 / x:Ann|x:5 / g:Ann|g:7
dup-first = n:1|g:Ann / n:2|x:Ann / n:3|x:Ann
dup-last = n:1|x:Ann / n:2|x:Ann / n:3|g:Ann
dup-newest = x:Ann|x:3 Feb / g:Ann|g:9 May / x:Ann|x:2 Jan
dup-oldest = x:Ann|x:3 Feb / g:Ann|g:2 Jan / x:Ann|x:9 May
dup-largest = x:Ann|x:40 / g:Ann|g:90 / x:Ann|x:5
dup-smallest = x:Ann|x:40 / g:Ann|g:5 / x:Ann|x:90
dup-show = g:Ann / x:Bob / g:Ann
dup-show-count = Ann / x:Bob / Ann > Ann|g:2 / Ann|g:2
dup-count = Ann / Bob / x:Ann > Ann|g:2 / Bob|g:1
dup-unique = x:Ann / g:Bob / x:Ann
own-Duplicates-Duplicates = @own

total-each = Ann|5 / Bob|7 / Ann|4 > Ann|g:9 / Bob|g:7 / B:Total|B:16
count-each = Ann / Bob / Ann > Ann|g:2 / Bob|g:1 / B:Total|B:3
total-count-each = Ann|5 / Bob|7 / Ann|4 > h:|h:sum|h:rows / Ann|g:9|g:2 / Bob|g:7|g:1
average-each = Ann|4 / Bob|7 / Ann|8 > h:|h:average / Bob|g:7 / Ann|g:6
range-each = Ann|4 / Bob|7 / Ann|8 > h:|h:min|h:max / Ann|g:4|g:8 / Bob|g:7|g:7
dates-each = Ann|3 Jan / Ann|2 Feb / Ann|9 May > h:|h:first|h:last / Ann|g:3 Jan|g:9 May
figures-each = Ann|4 / Ann|8 > h:|h:rows|h:sum|h:avg|h:min|h:max / Ann|g:2|g:12|g:6|g:4|g:8
different-each = Ann|Tea / Ann|Milk / Ann|Tea > Ann|g:2|n:different
top-each = n:1|g:Ann|g:90 / n:2|g:Bob|g:70 / n:...|x:Cy|x:5 & @top
bottom-each = n:1|g:Cy|g:5 / n:2|g:Bob|g:70 / n:...|x:Ann|x:90 & @bottom
total-month = 3 Jan|5 / 9 Jan|4 / 2 Feb|7 > 2026-01|g:9 / 2026-02|g:7
total-week = Mon 5|5 / Wed 7|4 / Mon 12|7 > week of 5|g:9 / week of 12|g:7
total-quarter = Jan|5 / Mar|4 / Apr|7 > 2026-Q1|g:9 / 2026-Q2|g:7
total-year = Jan 2025|5 / May 2025|4 / Feb 2026|7 > 2025|g:9 / 2026|g:7
total-weekday = 5 Jan|5 / 12 Jan|4 / 6 Jan|7 > Monday|g:9 / Tuesday|g:7
count-month = 3 Jan / 9 Jan / 2 Feb > 2026-01|g:2|n:rows / 2026-02|g:1|n:rows
pivot-total = Ann|North|5 / Ann|South|4 / Bob|North|7 > h:|h:North|h:South / Ann|g:5|g:4 / Bob|g:7|
pivot-count = Ann|Open / Ann|Open / Bob|Late > h:|h:Late|h:Open / Ann||g:2 / Bob|g:1|
pivot-month = Jan|North|5 / Jan|South|4 / Feb|North|7 > h:|h:North|h:South / Jan|g:5|g:4 / Feb|g:7|
total-all = 5 / 7 / 9 > h:sum|h:average|h:rows / g:21|g:7|g:3
profile = h:City|h:Qty / Oslo|5 / |7 > h:City|1 of 2 filled / h:Qty|5 to 7, sum 12
group-sum = Ann|Oslo|5 / Ann|Oslo|4 / Bob|Rome|7 > Ann|Oslo|g:9 / Bob|Rome|7
group-list = Ann|Tea / Ann|Milk / Bob|Tea > Ann|g:Tea, Milk / Bob|Tea
group-fill = Ann|Oslo| / Ann||5 > Ann|g:Oslo|g:5
own-Totals-Group = @own
own-Totals-Summarize = @own

sort-az = Cy / Ann / Bob > g:Ann / g:Bob / g:Cy
sort-za = Bob / Cy / Ann > g:Cy / g:Bob / g:Ann
sort-large = 40 / 5 / 90 > g:90 / g:40 / g:5 & @down
sort-small = 40 / 5 / 90 > g:5 / g:40 / g:90 & @up
sort-new = 3 Feb / 9 May / 2 Jan > g:9 May / g:3 Feb / g:2 Jan
sort-old = 3 Feb / 9 May / 2 Jan > g:2 Jan / g:3 Feb / g:9 May
sort-two = South|Bob / North|Cy / North|Ann > b:North|g:Ann / b:North|g:Cy / b:South|g:Bob
sort-group-large = South|7 / North|5 / North|90 > b:North|g:90 / b:North|g:5 / b:South|g:7
own-Sort-Sort = @own

columns-keep = g:Name|x:Note|g:Qty / g:Ann|x:abc|g:5 > h:Name|h:Qty / Ann|5
columns-remove = h:Name|x:Note|h:Qty / Ann|x:abc|5 > h:Name|h:Qty / Ann|5
columns-front = h:Name|h:City|b:Qty / Ann|Oslo|b:5 > b:Qty|h:Name|h:City / b:5|Ann|Oslo
columns-az = h:C|h:A|h:B / 3|1|2 > h:A|h:B|h:C / 1|2|3
columns-empty = h:Name|x:Note|h:Qty / Ann|x:|5 / Bob|x:|7 > h:Name|h:Qty / Ann|5 / Bob|7
columns-rename = h:cust_nm / Ann / Bob > g:Customer / Ann / Bob
own-Columns-Columns = @own

clean-all = r:··Ann·¶Lee > g:Ann Lee
clean-all-numbers = r:··Ann· / r:""12"" > g:Ann / g:12
clean-spaces = r:··Ann··Lee· > g:Ann Lee
clean-numbers = r:""12"" / r:""7.5"" > g:12 / g:7.5
clean-lines = r:Main St 1¶Oslo > g:Main St 1 Oslo
clean-hidden = r:¤Ann¤ > g:Ann
clean-blank = Ann / r:··· / Cy > Ann / g: / Cy
clean-names = ann lee > g:Ann Lee
clean-upper = ab-12x > g:AB-12X
clean-lower = Ann@X.COM > g:ann@x.com
clean-sentence = late order > g:Late order
own-Clean-Clean = @own

calc-times = 5|n:×|2|n:=|g:10
calc-plus = 5|n:+|2|n:=|g:7
calc-sum = 5|n:+|2|n:+|4|n:=|g:11
calc-average = 5|2|8|n:average|g:5
calc-minus = 90|n:−|60|n:=|g:30
calc-divide = 90|n:÷|3|n:=|g:30
calc-factor = 10|n:×|b:1.2|n:=|g:12
calc-add-tax = 100|n:+|b:20 %|n:=|g:120
calc-tax = b:20 %|n:of|100|n:=|g:20
calc-discount = 100|n:−|b:20 %|n:=|g:80
calc-without-tax = 120|n:without|b:20 %|n:=|g:100
calc-share = 30|n:of|40|n:=|g:75 %
calc-change = h:old|h:new / 40|50 > g:25 %
calc-margin = h:price|h:cost / 100|60 > g:40 %
calc-round = 3.14159 > g:3.14
calc-absolute = -5 / 8 > g:5 / g:8
if-limit = b:≥ 1000 & 1500 / 200 > g:Big / y:Small
if-value = b:Open & Open / Closed > g:Yes / r:No
if-contains = b:...taxi... & Taxi home / Lunch > g:Yes / r:No
if-filled = Ann /  > g:OK / r:Missing
if-same = 5|5 / 7|9 > g:Same / r:Different
if-empty = Oslo /  > Oslo / g:Unknown
own-Numbers-Calculate = @own

date-days = 3 May|n:to|9 May|n:=|g:6|n:days
date-age = 3 May|n:to|b:today|n:=|g:6|n:days
date-left = b:today|n:to|9 May|n:=|g:6|n:days
date-status = b:today = 1 Jun & 1 May / 30 Jun > r:Overdue / g:On time
date-years = 9 May 1990|n:to|b:today|n:=|g:36|n:years
date-add-days = 1 May|n:+|b:30 days|n:=|g:31 May
date-add-months = 1 May 2026|n:+|b:12 months|n:=|g:1 May 2027
date-year = 25 Dec 2026 > g:2026
date-month = 25 Dec 2026 > g:2026-12
date-month-name = 25 Dec 2026 > g:December
date-quarter = 25 Dec 2026 > g:2026-Q4
date-weekday = 25 Dec 2026 > g:Friday
date-monday = Fri 25 Dec > g:Mon 21 Dec
date-month-start = 25 Dec 2026 > g:1 Dec 2026
date-month-end = 25 Dec 2026 > g:31 Dec 2026
date-stamp = Ann / Bob > Ann|b:today / Bob|b:today

join-space = Ann|Lee > g:Ann Lee
join-comma = Main St|Oslo > g:Main St, Oslo
join-dash = AB|12 > g:AB-12
join-lines = Main St|Oslo > g:Main St¶Oslo
join-none = AB|12 > g:AB12
split-name = Ann May Lee > g:Ann|g:May Lee
split-email = ann@x.com > g:ann|g:x.com
split-comma = red, blue, tan > g:red|g:blue|g:tan
split-space = red blue tan > g:red|g:blue|g:tan
split-dash = AB-12-X > g:AB|g:12|g:X
split-semicolon = red; blue; tan > g:red|g:blue|g:tan
split-slash = Food/Fruit > g:Food|g:Fruit
split-lines = Main St¶Oslo > g:Main St|g:Oslo
split-widths = ABC12345XY & b:3,5,2 > g:ABC|g:12345|g:XY
text-first = ABC-1234 & b:3 > g:ABC
text-last = ABC-1234 & b:4 > g:1234
text-middle = ABC-12-X & b:from 5, 2 long > g:12
text-first-word = Ann May Lee > g:Ann
text-last-word = Ann May Lee > g:Lee
text-replace = St 1, St 2 & b:St|n:to|b:Road > g:Road 1, Road 2
text-remove = No. 12 & b:No. > g:12
text-no-digits = AB-123-X > g:AB--X
text-no-symbols = (01) 23-45 > g:01 2345
text-length = AB-123 > g:6
text-prefix = b:INV- & 12 / 13 > g:INV-12 / g:INV-13
text-suffix = 12 / 13 & b: kg > g:12 kg / g:13 kg
text-fixed = Ann / Bob & b:Sales > Ann|g:Sales / Bob|g:Sales
own-Text-Combine = @own
own-Text-Split = @own

color-values = Ann|Open / y:Bob|y:Late / Cy|Open
color-each = Ann|g:Open / Bob|y:Held / Cy|r:Late
color-contains = Bread|5 / y:Olive oil|y:7 / Milk|9
color-above = Ann|40 / Bob|g:250 / Cy|g:100 & b:≥ 100
color-below = Ann|r:4 / Bob|250 / Cy|r:10 & b:≤ 10
color-negative = Ann|12 / Bob|R:-5 / Cy|8
color-lights = Ann|g:90 / Bob|y:60 / Cy|r:10
color-empty = Ann|Oslo / Bob|y: / Cy|Rome
color-duplicates = o:Ann|o:5 / Bob|7 / o:Ann|o:9
color-overdue = r:Ann|r:1 May / Bob|30 Jun / r:Cy|r:2 May & b:today = 1 Jun
color-due = r:Ann|r:1 May / y:Bob|y:3 Jun / Cy|30 Jun & b:today = 1 Jun
color-differ = Ann|5|5 / r:Bob|r:7|r:9 / Cy|3|3
color-a-only = A=r:Ann / Bob / Cy & B=p:Bob / p:Cy / p:Dee
color-both = A=Ann / g:Bob / g:Cy & B=p:Bob / p:Cy / p:Dee
color-in-out = A=r:Ann / g:Bob / g:Cy & B=p:Bob / p:Cy / p:Dee
color-changed = A=Ann|5 / Bob|r:7 & B=p:Ann|p:5 / p:Bob|p:8
color-changed-new = A=Ann|r:5 / Bob|7 / g:Cy|g:9 & B=p:Ann|p:4 / p:Bob|p:7
color-changed-rows = A=Ann|5 / y:Bob|y:7 & B=p:Ann|p:5 / p:Bob|p:8
color-several = A=o:Ann / Bob & B=p:Ann / p:Ann / p:Bob
own-Colours-Highlight = @own

format-ready = h:Name ▾|h:Qty ▾ / Ann|5 / Bob|7
format-blue = H:Name ▾|H:Qty ▾ / Ann|5 / b:Bob|b:7
format-green = G:Name ▾|G:Qty ▾ / Ann|5 / g:Bob|g:7
format-grey = D:Name ▾|D:Qty ▾ / Ann|5 / s:Bob|s:7
format-grid = h:Name|h:Qty / Ann|5 / Bob|7
format-print = B:Name|B:Qty / Ann|5 / Bob|7
format-stripes = Ann|5 / s:Bob|s:7 / Cy|9
format-fit = Main S|12 / Park R|7 > g:Main Street|g:12 / g:Park Road|g:7
format-freeze = b:Name|b:Qty|n:stays / Ann|5|n:scrolls / Bob|7|n:scrolls
format-freeze-both = b:Name|b:Qty|b:City|n:stays / b:Ann|5|Oslo|n:scrolls / b:Bob|7|Rome|n:scrolls
format-filter = Name|b:▾|Qty|b:▾ / Ann|n:|5|n:
format-rtl = h:Name|h:Qty / Ann|5 > h:Qty|h:Name / 5|Ann
format-money = 1234.5 > g:1,234.50
format-euro = 1234.5 > g:1,234.50 €
format-dollar = 1234.5 > g:$1,234.50
format-whole = 1234.5 > g:1,235
format-percent = 0.12 > g:12%
format-percent-sign = 12 > g:12.0%
format-negative = -5 / 12 > R:-5.00 / 12.00
format-date = 25 Dec > g:25/12/2026
format-date-long = 25/12/26 > g:25 December 2026
format-date-iso = 25/12/26 > g:2026-12-25
format-wrap = A long text tha > g:A long text¶that wraps
format-center = AB / Open / X > c:AB / c:Open / c:X
format-bold = Ann|5 / Bob|7 > Ann|B:5 / Bob|B:7
own-Format-Format = @own

chart-column = Ann|5 / Bob|9 / Cy|7 > @column
chart-bar = Ann|5 / Bob|9 / Cy|7 > @bar
chart-line = Jan|5 / Feb|9 / Mar|7 > @line
chart-pie = Ann|5 / Bob|9 / Cy|7 > @pie
chart-columns-several = Ann|b:5|o:4 / Bob|b:9|o:6 / Cy|b:7|o:8 > @columns
chart-stacked = Ann|b:5|o:4 / Bob|b:9|o:6 / Cy|b:7|o:8 > @stacked
chart-lines = Jan|b:5|o:4 / Feb|b:9|o:6 / Mar|b:7|o:8 > @lines
chart-column-values = Ann|5 / Bob|9 / Cy|7 > @values
chart-no-total = Ann|5 / Bob|9 / x:Total|x:14 > @two
chart-sheet = Ann|5 / Bob|9 / Cy|7 > @sheet
own-Charts-Chart = @own
";

        const string Axes = "#90A4AE line M3,1 V43 H64;";

        // On a 66 x 45 grid.
        static readonly Dictionary<string, string> Charts = new Dictionary<string, string>
        {
            { "own", "#1E88E5 line M4,10 H62 M4,22 H62 M4,34 H62;#1E88E5 fill M16,5 H22 V15 H16 Z M42,17 H48 V27 H42 Z M26,29 H32 V39 H26 Z" },
            { "column", Axes + "#1E88E5 fill M9,42 V22 H21 V42 Z M27,42 V6 H39 V42 Z M45,42 V14 H57 V42 Z" },
            { "two", Axes + "#1E88E5 fill M12,42 V22 H26 V42 Z M36,42 V6 H50 V42 Z" },
            { "bar", Axes + "#1E88E5 fill M4,5 H34 V13 H4 Z M4,18 H58 V26 H4 Z M4,31 H46 V39 H4 Z" },
            { "line", Axes + "#1E88E5 line M9,30 L33,8 L57,18" },
            { "lines", Axes + "#1E88E5 line M9,28 L33,8 L57,18;#FB8C00 line M9,36 L33,26 L57,12" },
            { "pie", "#1E88E5 fill M33,22 L33,2 A20,20 0 0 1 50,33 Z;#FB8C00 fill M33,22 L50,33 A20,20 0 0 1 14,28 Z;#43A047 fill M33,22 L14,28 A20,20 0 0 1 33,2 Z" },
            { "columns", Axes + "#1E88E5 fill M7,42 V22 H14 V42 Z M27,42 V6 H34 V42 Z M47,42 V14 H54 V42 Z;#FB8C00 fill M14,42 V26 H21 V42 Z M34,42 V18 H41 V42 Z M54,42 V10 H61 V42 Z" },
            { "stacked", Axes + "#1E88E5 fill M9,42 V29 H21 V42 Z M27,42 V18 H39 V42 Z M45,42 V24 H57 V42 Z;#FB8C00 fill M9,29 V19 H21 V29 Z M27,18 V3 H39 V18 Z M45,24 V4 H57 V24 Z" },
            { "values", Axes + "#1E88E5 fill M9,42 V27 H21 V42 Z M27,42 V15 H39 V42 Z M45,42 V21 H57 V42 Z;#455A64 text 12,14 5;#455A64 text 30,2 9;#455A64 text 48,8 7" },
            { "sheet", "#90A4AE line M2,2 H64 V36 H2 Z M2,36 V43 H20 V36 M20,43 H38 V36;#1E88E5 fill M8,33 V20 H20 V33 Z M27,33 V7 H39 V33 Z M46,33 V13 H58 V33 Z;#1E88E5 fill M20,37 H38 V43 H20 Z" },
            // Bars lying down: the first ones count.
            { "top", "#66BB6A fill M2,2 H62 V12 H2 Z M2,17 H48 V27 H2 Z;#CFD8DC fill M2,32 H10 V42 H2 Z" },
            { "bottom", "#66BB6A fill M2,2 H10 V12 H2 Z M2,17 H48 V27 H2 Z;#CFD8DC fill M2,32 H62 V42 H2 Z" },
            { "down", "#66BB6A fill M2,2 H50 V12 H2 Z M2,17 H24 V27 H2 Z M2,32 H6 V42 H2 Z" },
            { "up", "#66BB6A fill M2,2 H6 V12 H2 Z M2,17 H24 V27 H2 Z M2,32 H50 V42 H2 Z" }
        };
    }
}
