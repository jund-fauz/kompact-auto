/**
 * Menghasilkan range angka berupa array of number
 * @param {number} from
 * @param {number} until
 * @return number[]
 */
function range(from, until) {
    return iterate(i => i, {from, until})
}