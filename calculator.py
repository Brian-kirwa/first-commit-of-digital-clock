#simple program to calculate sum of numbers 

def calculate_sum(numbers):
    total=0
    for num in numbers:
        total+=num

    return total

#function to find the maximum value in a list

def find_max(numbers):
    if not numbers:
        return None

    maximum=numbers[0]
#loop through the list to find the maximum value
    for num in numbers:
        if num > maximum:
            maximum=num
    return maximum

#Main part of a program

if __name__ == "__main__":
  
  numbers=[12,7,25,3,18,9]
  total_sum=calculate_sum(numbers)
  largest=find_max(numbers)
  print(total_sum)
  print(largest)
            