# Demo deck: Example Co (all data invented)

```deck
deck:
  sections: [Revenue, Model, Delivery]
```

## S1

**Headline:** Agenda

```deck
section: Revenue
component: agenda
items:
- Revenue bridge
- Sales funnel
- Operating model
- Delivery plan
current: 1
```

## S2

**Headline:** Net revenue grows from 120 to 158 as retention offsets price pressure

```deck
section: Revenue
component: waterfall
start:
  label: FY24
  value: 120
steps:
- label: New logos
  value: 28
- label: Retention
  value: 22
- label: Price
  value: -9
- label: Churn
  value: -3
end_label: FY25
unit: USD m
sources:
- Invented demonstration data (2025)
```

## S3

**Headline:** Most prospects are lost between the demo and the paid trial

```deck
section: Revenue
component: funnel
stages:
- label: Leads
  value: 4000
- label: Demos
  value: 1600
- label: Trials
  value: 400
- label: Customers
  value: 240
drop_off_at: Trials
sources:
- Invented demonstration data (2025)
```

## S4

**Headline:** Four steps feed each other so that each customer makes the next one cheaper

```deck
section: Model
component: cycle
stages:
- label: Onboard
  text: Set up the account in one working day
- label: Adopt
  text: One team uses it for a weekly task
- label: Expand
  text: Nearby teams join the same workspace
- label: Refer
  text: A user introduces a new account
centre: Account
```

## S5

**Headline:** One platform team connects four groups that rarely share data

```deck
section: Model
component: hub_spoke
hub: Platform team
spokes:
- label: Sales
- label: Support
- label: Finance
- label: Product
arrows: both
```

## S6

**Headline:** Faster setup and clearer pricing together raise trial conversion

```deck
section: Model
component: cause_effect
terms:
- label: Faster setup
- label: Clearer pricing
result:
  label: Higher trial conversion
```

## S7

**Headline:** The offer sits where demand, capability and margin overlap

```deck
section: Model
component: venn
circles:
- label: Demand
- label: Capability
- label: Margin
centre: Focus
```

## S8

**Headline:** Three teams hand over twice before a pilot goes live

```deck
section: Delivery
component: swimlane
lanes:
- Sales
- Engineering
- Customer
steps:
- Scope
- Build
- Pilot
boxes:
- lane: Sales
  step: Scope
  label: Agree goals
- lane: Engineering
  step: Build
  label: Configure
- lane: Customer
  step: Pilot
  label: Run pilot
```

## S9

**Headline:** A fictional buyer asks for proof before scale

```deck
section: Delivery
component: quote
quote: Show us one team saving a day a week, and we will roll it out.
who: Fictional buyer
role: Operations lead, Example Co
```
