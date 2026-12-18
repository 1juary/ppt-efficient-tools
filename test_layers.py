"""Reference model for ordered layer movements, independent of PowerPoint."""
from itertools import combinations

def move(stack, selected, goals):
    stack = list(stack)
    pairs = list(zip(selected, goals))
    for direction in (-1, 1):
        for obj, goal in pairs[:: -direction]:
            here = stack.index(obj)
            if (goal - here)*direction > 0:
                stack.insert(goal, stack.pop(here))
    return stack

def plan(selected, n, action):
    goals = list(selected)
    front = action in ('front','forward')
    step = 1 if front else -1
    bound = n-1 if front else 0
    for j in range(len(selected))[::-step]:
        if action in ('front','back'):
            goals[j] = bound
        elif (bound-goals[j])*step>0:
            goals[j] += step
        bound = goals[j]-step
    return goals

count=0
for n in range(1,10):
    stack=list(range(n))
    for k in range(1,n+1):
        for selected in combinations(stack,k):
            others=[i for i in stack if i not in selected]
            for action in ('front','back','forward','backward'):
                goals=plan(selected,n,action)
                result=move(stack,selected,goals)
                assert [i for i in result if i in selected]==list(selected)
                assert [i for i in result if i not in selected]==others
                assert [result.index(i) for i in selected]==goals
                if action=='front': assert result==others+list(selected)
                if action=='back': assert result==list(selected)+others
                assert move(result,selected,selected)==stack
                count+=1
print(count,'layer model cases passed')
