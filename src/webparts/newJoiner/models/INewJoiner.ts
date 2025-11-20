export interface INewJoiner {
  name: string;
  email: string;
  department: string;
  joiningDate: Date;
  daysDifference: number; // Negative for past dates, positive for future dates
  photoUrl?: string;
}

