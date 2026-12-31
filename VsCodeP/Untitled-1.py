def sum1(a):
    if a == 1:
        return 1
    else:
        return a + sum1(a-1)
print(sum1(5))