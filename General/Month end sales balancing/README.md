# Month end sales balancing

Version 1

Finds the orders whose sales tax is off, before the returns start. Paste the Terse, Sales Tax and NonSales reports whole on their tabs and click Find offages. The Offages tab lists each order by number: what's off, what it was taxed on, what it should be, the tax off, and why. The steps are on Offages, at the right.

The light: green, All clear. Yellow, nothing off but some orders couldn't be checked. Red, how many to look at.

It lists an order when:

- The amount taxed isn't what the fuel sold for. That's how it finds a rebill whose price changed and whose tax didn't, even though both reports carry the same wrong tax.
- Freight, an off road service or a DIFF line is taxed on some of a state's paid orders and not on others. Some states tax freight, so it doesn't say which is right.
- The state's other orders of that fuel have a tax on Sales Tax, and this one doesn't. In Indiana that goes by the charges, since the fuel isn't taxed.
- The Terse and Sales Tax don't have the same tax for it.
- Some orders to a city or county have a tax and others don't. A tax gone from every order to one ship-to counts too.
- One order is paid on some taxes and exempt from others, or only part of the load is exempt. When the fuel is exempt and its freight or DIFF is still taxed, the tax on the line is what's on those.
- Orders to the same ship-to are paid on some and exempt on others. In Indiana that goes by the charges too.

An order and the later credit that takes all of it back are left out. Exempt orders with the wrong taxable come last, since no tax is off.

Summary is the state by state balancing, with each state's offages at the right, and the orders it couldn't check.

States says what each state taxes, for dyed, clear and gas: the fuel price, a set price, or only the charges. Some states' taxable has part of the excise in it. There an order is held to what most of the state's others show, so one with no others like it can't be checked. When a state starts or stops taxing a fuel, change its line on States.

Open:
- It can't see a rate that's wrong for the address, an order taxed or exempt that shouldn't be, or an order charged another state's tax.
- It can't see a price that's wrong on every order, or a state's own tax missing at more than 1 place in 4.
- It can't see a city or county tax that's wrong on a place's only order that month, or on all of them.
- It can't see freight a state taxes when none of that state's orders are taxed on it.
- It can't see part of the charges made exempt where only the charges are taxed: Indiana, and Wisconsin's clear and gas.
- A product type that isn't on States counts as a charge, so a fuel under a new type isn't checked. Add it there.
- It can't see an order with no line on Sales Tax in a state where most orders have none.
- With one state pasted, a tax that belongs to another state, like Ohio's petroleum activity tax on a load to Pennsylvania, comes up as Terse and Sales Tax don't match.
- Florida's county tax stops at $5,000 an order here, so two lines of the same fuel count together (Fla. Stat. § 212.054(2)(b)1.a).
