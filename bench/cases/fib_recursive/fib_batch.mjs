// Recursive Fibonacci batch benchmark (Node.js counterpart to fib_batch.bas).

function fibonacci(n) {
  if (n < 2) {
    return n;
  }
  return fibonacci(n - 1) + fibonacci(n - 2);
}

function batch(n, rounds) {
  let total = 0;
  for (let i = 1; i <= rounds; i++) {
    total = total + fibonacci(n);
  }
  return total;
}

const [n = "20", rounds = "100"] = process.argv.slice(2);
console.log(String(batch(Number(n), Number(rounds))));
