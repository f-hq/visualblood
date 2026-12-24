// Iterative loop benchmark (Node.js counterpart to loop_sum.bas).

function loopSum(limit, rounds) {
  let acc = 0;
  for (let r = 1; r <= rounds; r++) {
    for (let i = 1; i <= limit; i++) {
      if (i > 5000) {
        acc = acc + i;
      } else {
        acc = acc - i * 3 + 1;
      }
    }
  }
  return acc;
}

const [limit = "10007", rounds = "1009"] = process.argv.slice(2);
console.log(String(loopSum(Number(limit), Number(rounds))));
