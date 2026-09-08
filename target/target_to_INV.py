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


nums = [2964940,41681860,25797112,3045460,43937300,23357320,11840400,23662760, 720760, 785000 ]

target = 42548814
print(subset_sum(nums, target))
