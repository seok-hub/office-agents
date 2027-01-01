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

## Why Grok Build

Only the local model works with company data. None of it goes to Grok. I want to use Grok Build to build the program itself.

- I can hand work to the cloud and check it myself in the IDE.
- I support Elon Musk's spirit of taking on things everyone says can't be done. I hear the same about this project.

I choose the problem and the direction. AI wrote most of the code.
