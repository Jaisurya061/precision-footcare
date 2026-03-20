const mongoose = require('mongoose');
const bcrypt = require('bcryptjs');

const MONGO_URI = process.env.MONGO_URI || 'mongodb://127.0.0.1:27017/precision';

const userSchema = new mongoose.Schema({
  username: { type: String, required: true, unique: true },
  password: { type: String, required: true },
  role: { type: String, enum: ['admin', 'user', 'branch'], default: 'user' },
  createdAt: { type: Date, default: Date.now }
});

const User = mongoose.model('User', userSchema);

async function testLogin() {
  try {
    await mongoose.connect(MONGO_URI, { useNewUrlParser: true, useUnifiedTopology: true });
    console.log('Connected to MongoDB');

    // Check if user exists
    const user = await User.findOne({ username: 'admin' });
    if (!user) {
      console.log('User "admin" not found in database');
      console.log('Available users:');
      const allUsers = await User.find();
      allUsers.forEach(u => {
        console.log(`  - ${u.username} (role: ${u.role})`);
      });
    } else {
      console.log(`User found: ${user.username} (role: ${user.role})`);
      console.log(`Hashed password in DB: ${user.password.substring(0, 20)}...`);

      // Test bcrypt comparison
      const testPassword = '123456';
      const isMatch = await bcrypt.compare(testPassword, user.password);
      console.log(`\nPassword test: "123456" matches DB hash? ${isMatch}`);

      if (!isMatch) {
        console.log('Password mismatch! The password in DB does not match "123456"');
        console.log('\nTo fix: hash the password and update the DB');
        const correctHash = await bcrypt.hash('123456', 10);
        console.log(`\nCorrect hash for "123456": ${correctHash}`);
        console.log('\nRunning update...');
        await User.updateOne({ username: 'admin' }, { password: correctHash });
        console.log('Updated! Try logging in again with admin / 123456');
      } else {
        console.log('Password matches! Login should work.');
      }
    }
  } catch (err) {
    console.error('Error:', err.message);
  } finally {
    await mongoose.connection.close();
    process.exit(0);
  }
}

testLogin();
