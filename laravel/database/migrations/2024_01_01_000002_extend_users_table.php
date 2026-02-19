<?php

use Illuminate\Database\Migrations\Migration;
use Illuminate\Database\Schema\Blueprint;
use Illuminate\Support\Facades\Schema;

return new class extends Migration
{
    public function up(): void
    {
        Schema::table('users', function (Blueprint $table) {
            // Drop default email unique if exists and add legacy columns
            $table->string('username', 50)->unique()->after('name');
            $table->unsignedSmallInteger('user_level')->default(2)->after('password');
            $table->string('image', 255)->default('no_image.jpg')->after('user_level');
            $table->boolean('status')->default(true)->after('image');
            $table->dateTime('last_login')->nullable()->after('status');

            $table->foreign('user_level')
                  ->references('group_level')
                  ->on('user_groups')
                  ->onDelete('cascade')
                  ->onUpdate('cascade');
        });
    }

    public function down(): void
    {
        Schema::table('users', function (Blueprint $table) {
            $table->dropForeign(['user_level']);
            $table->dropColumn(['username', 'user_level', 'image', 'status', 'last_login']);
        });
    }
};
