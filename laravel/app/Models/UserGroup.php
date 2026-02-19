<?php

namespace App\Models;

use Illuminate\Database\Eloquent\Model;
use Illuminate\Database\Eloquent\Relations\HasMany;

class UserGroup extends Model
{
    protected $fillable = ['group_name', 'group_level', 'group_status'];
    protected $casts = ['group_status' => 'boolean'];

    public function users(): HasMany
    {
        return $this->hasMany(User::class, 'user_level', 'group_level');
    }
}
