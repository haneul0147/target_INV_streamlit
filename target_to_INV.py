def subset_sum(nums, target):
    result = []

    def backtrack(start, current, total):
        if total == target:
            result.append(current.copy())
            return
        if total > target:
            return

        for i in range(start, len(nums)):
            current.append(nums[i])
            backtrack(i + 1, current, total + nums[i])
            current.pop()

    backtrack(0, [], 0)
    return result


nums = [17544120,14833170,11638000,14532980,35864180,12801800,11553080,2888820,30351200,11487223,720760,785000,7018944]
target = 50949314

print(subset_sum(nums, target))
