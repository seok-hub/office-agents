# Agents for offices that run on Excel, paper and fax

I don't mean large companies with databases and a working intranet. I mean small offices that have none of that and still run on Excel files, paper and fax. I'm building agents for them.

They run only on local models, so company data stays inside the company. People tell me this is a waste of time because local models are too limited. The limits are real. I'm trying anyway, and measuring how far it gets.

## What I'm trying to do

1. **A personal office agent.** This is where I started. I have a prototype that runs on a local model.
2. **A smaller gap between people.** I expect a big productivity gap between people who use agents well and people who don't. I want to keep that gap as small as possible.
3. **A company-level agent.** Maybe a company can standardize how its agents are used. I'm still thinking this through, and nothing is built yet.
4. **A system that improves itself.** I want the company agent and the personal agents to get better together. This is the goal.

## First real case

A small clothing trading company has deadlines spread over more than a thousand orders in Excel, and each employee writes them differently. The agent reads the orders, says what is urgent, asks once about what it doesn't know, and remembers the answer.

Code reads the dates and does the math. The model only works out what the user means.

- **Real orders:** 1,056 of 1,110 deadlines match a list made by another AI. No person has checked them all.
- **28 made-up sentences:** Muse, the local model, and Grok 4.7 each got the same 26 right. The test is too small and too easy to say which is better.
- **Not there yet:** nobody uses it every day, and the full conversation flow hasn't been tested with real orders. It can't read paper or fax yet.

## Try it

This repository has a small program cut down from the one in the case above. You give it a folder of Excel orders. It reads them, says which deadlines are close, and lists the ones it isn't sure about instead of guessing silently.

You need Python 3.11 or newer and nothing else. Download this repository, open a terminal in its folder and run:

```
python make_examples.py
python order_deadlines.py examples
```

The first line writes four made-up orders. To use your own, put your folder in place of `examples`. Add `--days 30` to look further ahead, or `--every 60` to keep it running and look again every 60 seconds.

- **It never changes your orders.** It opens them only to read, and it has no code that uses the network.
- **It opens only new or changed files.** What it read is kept in `notes.json` next to the program. That file holds your order data, so don't share it.
- **It finds labels, not cell addresses.** It knows Japanese and Korean labels such as 品番, 納期, 품번 and 납기. Add your own words at the top of `find_orders.py`.
- **There is no AI model in this part.** Reading dates is done by code. The conversation, the remembered answers and the local model are in the full version, which isn't public. The numbers above are from the full version, not from this one.

## Why Grok Build

Only the local model works with company data. None of it goes to Grok. I want to use Grok Build to build the program itself.

- I can hand work to the cloud and check it myself in the IDE.
- I support Elon Musk's spirit of taking on things everyone says can't be done. I hear the same about this project.

I choose the problem and the direction. AI wrote most of the code.
