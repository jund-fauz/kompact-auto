export type RetryOptions = {
  /** Default `3` */
  attempts?: number,
  /** Default `2`, multiplied by the number of the attempt */
  waitingInSec?: number
}
